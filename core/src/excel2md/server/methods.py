"""Các method JSON-RPC của máy chủ: ping, convert, ask, ai_status, get_sheet_grid, shutdown.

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
from excel2md.ai.config import import_litellm
from excel2md.export import DEFAULT_MAX_ROWS, ConvertOptions, Document, render_markdown
from excel2md.incremental import (
    BASELINE_NONE,
    append_changelog,
    build_state,
    changelog_path,
    diff_states,
    load_state,
    save_state,
    state_path,
)

from .cache import CacheResult, DocumentCache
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
# history của ask: số lượt tối đa nhận (lõi chỉ dùng MAX_HISTORY_TURNS lượt cuối)
MAX_HISTORY_ITEMS = 50
# Số ký tự đầu file .md đã có được đọc để nhận front matter của excel2md (chống ghi đè).
OWNERSHIP_PROBE_CHARS = 4096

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


def _made_by_excel2md(target: Path) -> bool:
    """True nếu file .md chưa có hoặc do excel2md tạo (front matter YAML có dòng
    'source:'); file .md khác của người dùng không được ghi đè."""
    try:
        with target.open(encoding="utf-8", errors="replace") as f:
            head = f.read(OWNERSHIP_PROBE_CHARS)
    except FileNotFoundError:
        return True
    except OSError:
        return False  # không đọc được thì không dám ghi đè
    lines = head.splitlines()
    if not lines or lines[0].strip() != "---":
        return False
    for line in lines[1:]:
        if line.strip() == "---":
            return False
        if line.startswith("source:"):
            return True
    return False


def convert(state: ServerState, params: Any, ctx: RequestContext) -> dict[str, Any]:
    p = _params_dict(params)
    path = _file_path(p)
    options = _convert_options(p)
    out = _get(p, "out", str)
    incremental = _get(p, "incremental", bool, False)
    loaded = state.cache.load(path, options)
    doc = loaded.document
    ctx.check()
    text = render_markdown(doc, max_rows=options.max_rows)
    target = _markdown_target(path, out)
    if not _made_by_excel2md(target):
        raise RpcError(
            FILE_WRITE_ERROR,
            f"Đã có file '{target.name}' không phải do ExcelMind tạo nên không ghi đè. "
            "Đổi tên file đó hoặc đặt excelmind.outputDir sang thư mục khác.",
            {"path": str(target)},
        )
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(text, encoding="utf-8", newline="\n")
    except OSError as e:
        logger.debug("Lỗi ghi file %s", target, exc_info=True)
        raise RpcError(
            FILE_WRITE_ERROR,
            f"Không ghi được '{target}': {e.strerror or type(e).__name__}.",
        ) from None
    result: dict[str, Any] = {
        "markdown_path": str(target.resolve()),
        "warnings": list(doc.warnings),
        "summary": summarize(doc),
        "cached": loaded.cached,
        "rebuilt_sheets": loaded.rebuilt,
    }
    changes = _sync_state(path, target, loaded, options, incremental)
    if incremental:
        result["changes"] = changes
        result["changelog_path"] = str(changelog_path(target).resolve())
        if changes is not None and changes["has_changes"]:
            ctx.send(
                "document/changed",
                {"path": str(path.resolve()), "changes": changes},
            )
    return result


def _sync_state(
    source: Path,
    markdown: Path,
    loaded: CacheResult,
    options: ConvertOptions,
    incremental: bool,
) -> dict[str, Any] | None:
    """Ghi trạng thái đồng bộ (.excel2md/<file>.cache.json) làm mốc cho lần sau; khi
    incremental thì so với mốc cũ, ghi nhật ký và trả tóm tắt thay đổi.

    Lỗi ghi trạng thái/nhật ký không làm hỏng convert (file .md đã ghi xong), chỉ ghi log.
    """
    new = build_state(loaded.workbook, loaded.document, options, loaded.hashes)
    path = state_path(source, markdown)
    changes = None
    try:
        if incremental:
            changes = diff_states(load_state(path), new)
            if changes["has_changes"] or changes["baseline"] == BASELINE_NONE:
                append_changelog(
                    changelog_path(markdown), source.name, changes["summary"]
                )
        save_state(path, new)
    except OSError:
        logger.warning("Không ghi được trạng thái đồng bộ của %s", source.name)
        logger.debug("Chi tiết", exc_info=True)
    return changes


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


def _history(p: dict[str, Any]) -> list[dict[str, str]]:
    """Tham số history của ask: [{question, answer}] (chuỗi); sai kiểu thì lỗi -32602."""
    items = _get(p, "history", list, [])
    turns: list[dict[str, str]] = []
    for item in items[-MAX_HISTORY_ITEMS:]:
        if not isinstance(item, dict):
            raise RpcError(
                INVALID_PARAMS, "Mỗi mục của 'history' phải là {question, answer}."
            )
        question, answer = item.get("question"), item.get("answer")
        if not isinstance(question, str) or not isinstance(answer, str):
            raise RpcError(
                INVALID_PARAMS, "Mục của 'history' cần 'question' và 'answer' là chuỗi."
            )
        turns.append({"question": question, "answer": answer})
    return turns


def ask(state: ServerState, params: Any, ctx: RequestContext) -> dict[str, Any]:
    p = _params_dict(params)
    path = _file_path(p)
    question = _get(p, "question", str, required=True)
    if not question.strip():
        raise RpcError(INVALID_PARAMS, "Câu hỏi đang trống.")
    model = _get(p, "model", str)
    tools = _get(p, "tools", bool, True)
    history = _history(p)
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
            history=history,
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
            history=history,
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


def ai_status(state: ServerState, params: Any, ctx: RequestContext) -> dict[str, Any]:
    """Model sẽ dùng và máy chủ có API key cho nó không (không bao giờ trả giá trị key).

    has_key: true = đủ biến môi trường; false = thiếu biến dạng *_API_KEY; null = không biết
    (chưa chọn model, nhà cung cấp không dùng API key như Ollama/Vertex, hoặc kiểm tra lỗi).
    """
    p = _params_dict(params)
    model = _get(p, "model", str)
    try:
        config = load_config(model or None)
    except AIError as e:
        return {"model": None, "has_key": None, "missing_keys": [], "message": str(e)}
    ctx.check()
    try:
        env = import_litellm().validate_environment(model=config.model)
    except Exception:
        logger.debug("validate_environment lỗi với %s", config.model, exc_info=True)
        return {"model": config.model, "has_key": None, "missing_keys": []}
    missing = [str(k) for k in env.get("missing_keys") or []]
    if env.get("keys_in_environment"):
        has_key: bool | None = True
    elif any(k.endswith("_API_KEY") for k in missing):
        has_key = False
    else:
        has_key = None
    return {"model": config.model, "has_key": has_key, "missing_keys": missing}


def get_sheet_grid(
    state: ServerState, params: Any, ctx: RequestContext
) -> dict[str, Any]:
    p = _params_dict(params)
    path = _file_path(p)
    sheet = _get(p, "sheet", (str, int))
    max_rows = _positive_int(p, "max_rows", DEFAULT_GRID_ROWS, MAX_GRID_ROWS)
    max_cols = _positive_int(p, "max_cols", DEFAULT_GRID_COLS, MAX_GRID_COLS)
    start_row = _positive_int(p, "start_row", 1, 10**7)
    workbook = state.cache.workbook(path)
    ctx.check()
    try:
        return sheet_grid(workbook, sheet, max_rows, max_cols, start_row)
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
    "ai_status": ai_status,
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
