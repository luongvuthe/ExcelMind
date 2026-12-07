"""Các method JSON-RPC của máy chủ: ping, convert, ask, get_sheet_grid, shutdown.

Mỗi handler nhận (state, params, ctx) và trả kết quả JSON; lỗi ném RpcError (hoặc ReaderError,
AIError: app.py đổi sang mã lỗi riêng). Handler chỉ gọi pipeline/export/ai, không chứa logic
xử lý Excel. Đặc tả đầy đủ: docs/RPC.md.
"""

from __future__ import annotations

import json
import logging
import threading
from collections.abc import Callable
from dataclasses import dataclass, field
from importlib import metadata
from pathlib import Path
from typing import Any

from excel2md.ai import AIError, Answer, AnswerStream, load_config
from excel2md.ai import ask as ask_ai
from excel2md.export import DEFAULT_MAX_ROWS, ConvertOptions, Document, render_markdown

from .cache import DocumentCache
from .grid import (
    DEFAULT_GRID_COLS,
    DEFAULT_GRID_ROWS,
    MAX_GRID_COLS,
    MAX_GRID_ROWS,
    sheet_grid,
)
from .protocol import (
    FILE_NOT_FOUND,
    FILE_WRITE_ERROR,
    INVALID_PARAMS,
    REQUEST_CANCELLED,
    RpcError,
)

logger = logging.getLogger(__name__)

# Kết quả công cụ trong notification/tóm tắt: danh sách dài hơn số này bị cắt
SUMMARY_LIST_ITEMS = 5
# Chuỗi tham số công cụ không phải JSON: cắt bớt khi gửi cho client
MAX_ARGS_CHARS = 2000

Notify = Callable[[str, dict[str, Any]], None]


class RequestCancelled(Exception):
    """Request đã bị client hủy ($/cancelRequest)."""


@dataclass
class RequestContext:
    """Thông tin một request đang chạy: id, cờ hủy, hàm gửi notification."""

    id: Any
    notify: Notify
    cancelled: threading.Event = field(default_factory=threading.Event)

    def check(self) -> None:
        """Ném RequestCancelled nếu request đã bị hủy (gọi ở các điểm kiểm tra)."""
        if self.cancelled.is_set():
            raise RequestCancelled()

    def send(self, method: str, params: dict[str, Any]) -> None:
        """Gửi notification của request này (bỏ qua nếu đã hủy)."""
        if not self.cancelled.is_set():
            self.notify(method, params)


@dataclass
class ServerState:
    """Trạng thái dùng chung giữa các request."""

    cache: DocumentCache = field(default_factory=DocumentCache)
    shutting_down: threading.Event = field(default_factory=threading.Event)


# ------------------------------------------------------------ đọc tham số


def _params_dict(params: Any) -> dict[str, Any]:
    if params is None:
        return {}
    if not isinstance(params, dict):
        raise RpcError(INVALID_PARAMS, "Tham số phải là một object JSON (theo tên).")
    return params


def _get(
    params: dict[str, Any],
    name: str,
    kind: type | tuple[type, ...],
    default: Any = None,
    required: bool = False,
) -> Any:
    value = params.get(name)
    if value is None:
        if required:
            raise RpcError(INVALID_PARAMS, f"Thiếu tham số '{name}'.")
        return default
    # bool là lớp con của int: không nhận true/false cho tham số số
    is_bool = isinstance(value, bool)
    kinds = kind if isinstance(kind, tuple) else (kind,)
    if not isinstance(value, kinds) or (is_bool and bool not in kinds):
        raise RpcError(INVALID_PARAMS, f"Tham số '{name}' sai kiểu.")
    return value


def _positive_int(params: dict[str, Any], name: str, default: int, limit: int) -> int:
    value = _get(params, name, int, default)
    if value < 1:
        raise RpcError(INVALID_PARAMS, f"Tham số '{name}' phải lớn hơn 0.")
    return min(value, limit)


def _file_path(params: dict[str, Any]) -> Path:
    raw = _get(params, "path", str, required=True)
    if not raw.strip():
        raise RpcError(INVALID_PARAMS, "Tham số 'path' đang trống.")
    path = Path(raw).expanduser()
    if not path.exists():
        raise RpcError(
            FILE_NOT_FOUND, f"Không tìm thấy file '{path}'.", {"path": str(path)}
        )
    return path


def _convert_options(params: dict[str, Any]) -> ConvertOptions:
    raw = _get(params, "options", dict, {})
    return ConvertOptions(
        max_rows=_positive_int(raw, "max_rows", DEFAULT_MAX_ROWS, 10**9),
        include_formulas=_get(raw, "include_formulas", bool, False),
        include_hidden=_get(raw, "include_hidden", bool, False),
    )


# ------------------------------------------------------------ method


def ping(state: ServerState, params: Any, ctx: RequestContext) -> dict[str, Any]:
    try:
        version = metadata.version("excel2md")
    except metadata.PackageNotFoundError:
        version = "unknown"
    return {"name": "excel2md", "version": version}


def summarize(doc: Document) -> dict[str, int]:
    return {
        "sheets": len(doc.sheets),
        "tables": doc.n_tables,
        "rows": sum(len(t.rows) for s in doc.sheets for t in s.tables),
    }


def _markdown_target(source: Path, out: str | None) -> Path:
    """File .md đích: mặc định <tên>.md cạnh file gốc; out là file .md hoặc thư mục."""
    if out is None:
        return source.with_suffix(".md")
    target = Path(out).expanduser()
    if target.is_dir() or (not target.exists() and target.suffix.lower() != ".md"):
        return target / f"{source.stem}.md"
    return target


def convert(state: ServerState, params: Any, ctx: RequestContext) -> dict[str, Any]:
    p = _params_dict(params)
    path = _file_path(p)
    options = _convert_options(p)
    out = _get(p, "out", str)
    doc, cached = state.cache.document(path, options)
    ctx.check()
    text = render_markdown(doc, max_rows=options.max_rows)
    target = _markdown_target(path, out)
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(text, encoding="utf-8", newline="\n")
    except OSError as e:
        logger.debug("Lỗi ghi file %s", target, exc_info=True)
        raise RpcError(
            FILE_WRITE_ERROR,
            f"Không ghi được '{target}': {e.strerror or type(e).__name__}.",
        ) from None
    return {
        "markdown_path": str(target.resolve()),
        "warnings": list(doc.warnings),
        "summary": summarize(doc),
        "cached": cached,
    }


def _short(value: Any) -> Any:
    """Rút gọn kết quả công cụ: danh sách dài chỉ giữ vài phần tử đầu."""
    if isinstance(value, list) and len(value) > SUMMARY_LIST_ITEMS:
        return [_short(v) for v in value[:SUMMARY_LIST_ITEMS]] + ["…"]
    if isinstance(value, list):
        return [_short(v) for v in value]
    if isinstance(value, dict):
        return {k: _short(v) for k, v in value.items()}
    return value


def summarize_tool_call(call: dict[str, Any]) -> dict[str, Any]:
    """{args, result} của một lần gọi query_table, gọn để hiển thị trên giao diện."""
    args = call.get("args")
    if isinstance(args, str):
        try:
            args = json.loads(args)
        except json.JSONDecodeError:
            args = args[:MAX_ARGS_CHARS]
    result = call.get("result")
    summary = _short(result) if isinstance(result, dict) else result
    if isinstance(result, dict):
        for key in ("rows", "groups", "source_rows"):
            if isinstance(result.get(key), list):
                summary[f"n_{key}"] = len(result[key])
    return {"args": args, "result": summary}


def _answer_result(answer: Answer) -> dict[str, Any]:
    return {
        "text": answer.text,
        "model": answer.model,
        "input_tokens": answer.input_tokens,
        "output_tokens": answer.output_tokens,
        "elapsed": round(answer.elapsed, 3),
        "tool_calls": [summarize_tool_call(c) for c in answer.tool_calls],
        "context": {
            "truncated": answer.context.truncated,
            "tokens": answer.context.tokens,
        },
    }


def ask(state: ServerState, params: Any, ctx: RequestContext) -> dict[str, Any]:
    p = _params_dict(params)
    path = _file_path(p)
    question = _get(p, "question", str, required=True)
    if not question.strip():
        raise RpcError(INVALID_PARAMS, "Câu hỏi đang trống.")
    model = _get(p, "model", str)
    tools = _get(p, "tools", bool, True)
    # history: để sẵn cho hội thoại nhiều lượt (P11b), hiện chưa dùng
    _get(p, "history", list, [])
    config = load_config(model or None)
    doc, _ = state.cache.document(path)
    ctx.check()

    if tools:

        def on_tool_call(call: dict[str, Any]) -> None:
            ctx.check()
            ctx.send(
                "ask/progress",
                {"request_id": ctx.id, "tool_call": summarize_tool_call(call)},
            )

        result = ask_ai(
            doc,
            question,
            config.model,
            tools=True,
            on_tool_call=on_tool_call,
        )
        assert isinstance(result, Answer)
        answer = result
    else:
        stream = ask_ai(
            doc,
            question,
            config.model,
            stream=True,
            token_budget=config.token_budget,
        )
        assert isinstance(stream, AnswerStream)
        for chunk in stream:
            ctx.check()
            ctx.send("ask/chunk", {"request_id": ctx.id, "text": chunk})
        if stream.answer is None:
            raise AIError("Không nhận được câu trả lời từ model.")
        answer = stream.answer
    ctx.check()
    return _answer_result(answer)


def get_sheet_grid(
    state: ServerState, params: Any, ctx: RequestContext
) -> dict[str, Any]:
    p = _params_dict(params)
    path = _file_path(p)
    sheet = _get(p, "sheet", (str, int))
    max_rows = _positive_int(p, "max_rows", DEFAULT_GRID_ROWS, MAX_GRID_ROWS)
    max_cols = _positive_int(p, "max_cols", DEFAULT_GRID_COLS, MAX_GRID_COLS)
    workbook = state.cache.workbook(path)
    ctx.check()
    try:
        return sheet_grid(workbook, sheet, max_rows, max_cols)
    except KeyError:
        names = [s.name for s in workbook.sheets]
        raise RpcError(
            INVALID_PARAMS,
            f"Không có sheet '{sheet}'. Các sheet: {', '.join(names) or '(không có)'}.",
            {"sheets": names},
        ) from None


def shutdown(state: ServerState, params: Any, ctx: RequestContext) -> None:
    state.shutting_down.set()


Handler = Callable[[ServerState, Any, RequestContext], Any]

METHODS: dict[str, Handler] = {
    "ping": ping,
    "convert": convert,
    "ask": ask,
    "get_sheet_grid": get_sheet_grid,
    "shutdown": shutdown,
}

__all__ = [
    "METHODS",
    "REQUEST_CANCELLED",
    "RequestCancelled",
    "RequestContext",
    "ServerState",
]
