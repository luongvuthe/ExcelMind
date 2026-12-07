"""Vòng lặp gọi công cụ (function calling): AI gọi query_table, Python chạy truy vấn trên
dữ liệu đã làm sạch, trả kết quả cho AI, đến khi AI trả lời xong.

Dùng chung cho `ask(..., tools=True)` và bộ đánh giá (eval/run_eval.py, chế độ ours_tools):
hàm gọi model được truyền vào để bên gọi tự lo giới hạn tốc độ, thử lại, cache.
"""

from __future__ import annotations

import json
import logging
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from excel2md.export import Document

from .query import TOOL_SPEC, run_query

logger = logging.getLogger(__name__)

# Số lượt gọi công cụ tối đa trước khi buộc AI trả lời
MAX_TOOL_ROUNDS = 5
# Độ dài tối đa (ký tự) của kết quả công cụ gửi lại cho AI
MAX_RESULT_CHARS = 20_000

TOOLS_PROMPT = """\
Bạn có công cụ query_table để truy vấn trực tiếp các bảng (dữ liệu đã làm sạch, đã loại dòng \
tổng). Quy tắc khi dùng công cụ:
- Câu hỏi cần đếm, cộng, trung bình, lớn nhất/nhỏ nhất, xếp hạng/top-k, lọc theo điều kiện số \
hoặc ngày, so sánh giữa các nhóm: PHẢI gọi query_table, KHÔNG tự tính nhẩm từ bảng dữ liệu.
- Tra cứu một giá trị của một dòng cụ thể có thể đọc trực tiếp dữ liệu (hoặc dùng công cụ nếu \
dữ liệu bị rút gọn).
- Dùng đúng tên sheet, số bảng (## Bảng n) và tên cột trong phần Cấu trúc. Công cụ báo lỗi \
thì sửa truy vấn và gọi lại.
- Lọc chữ bằng op "=" (không phân biệt hoa thường, dấu) hoặc "contains"; tỉ lệ phần trăm ghi \
theo đơn vị % (85.3).
- Trả lời dựa trên kết quả công cụ; nêu nguồn bằng các số "Dòng"/source_rows mà công cụ trả về.
"""

# Lời nhắc khi model trả về rỗng (thử lại một lần)
EMPTY_RETRY_PROMPT = (
    "Bạn chưa đưa ra câu trả lời. Hãy trả lời câu hỏi bằng chữ dựa trên dữ liệu và kết quả "
    "công cụ đã có (có thể gọi query_table nếu còn thiếu)."
)

# call_model(messages, tools, tool_choice) -> phản hồi kiểu LiteLLM/OpenAI
ModelCall = Callable[[list[dict[str, Any]], list[dict[str, Any]], str], Any]
# execute(name, arguments) -> kết quả JSON của một lần gọi công cụ
ToolExecutor = Callable[[str, str | dict], dict]
# on_tool_call({"args", "result"}) -> None: báo tiến độ sau mỗi lần gọi công cụ (máy chủ P8)
ToolCallback = Callable[[dict[str, Any]], None]


@dataclass
class ToolRun:
    """Kết quả một lần hỏi có dùng công cụ."""

    text: str
    input_tokens: int = 0
    output_tokens: int = 0
    # Mỗi lần gọi công cụ: {"args": ..., "result": ...}
    calls: list[dict[str, Any]] = field(default_factory=list)


def _get(obj: Any, name: str) -> Any:
    if isinstance(obj, dict):
        return obj.get(name)
    return getattr(obj, name, None)


def _message_dict(message: Any) -> dict[str, Any]:
    """Tin nhắn assistant (có tool_calls) để gửi lại cho model ở lượt sau."""
    if hasattr(message, "model_dump"):
        data = message.model_dump(exclude_none=True)
    elif isinstance(message, dict):
        data = dict(message)
    else:  # đối tượng giả trong test
        data = {
            "role": "assistant",
            "content": _get(message, "content"),
            "tool_calls": [
                {
                    "id": _get(tc, "id"),
                    "type": "function",
                    "function": {
                        "name": _get(_get(tc, "function"), "name"),
                        "arguments": _get(_get(tc, "function"), "arguments"),
                    },
                }
                for tc in _get(message, "tool_calls") or []
            ],
        }
    data["role"] = "assistant"
    if data.get("content") is None:
        data["content"] = ""
    return data


def _usage(response: Any) -> tuple[int, int]:
    usage = _get(response, "usage")
    if usage is None:
        return 0, 0
    return int(_get(usage, "prompt_tokens") or 0), int(
        _get(usage, "completion_tokens") or 0
    )


def execute_call(document: Document, name: str, arguments: str | dict) -> dict:
    """Chạy một lần gọi công cụ; tham số hỏng hoặc tên lạ trả {"error": ...}."""
    if name != "query_table":
        return {"error": f"Không có công cụ '{name}'. Chỉ có query_table."}
    try:
        args = json.loads(arguments) if isinstance(arguments, str) else dict(arguments)
    except (json.JSONDecodeError, TypeError, ValueError):
        return {"error": "Tham số không phải JSON hợp lệ."}
    if not isinstance(args, dict):
        return {"error": "Tham số phải là một object JSON."}
    return run_query(document, args)


def run_tool_loop(
    document: Document,
    messages: list[dict[str, Any]],
    call_model: ModelCall,
    max_rounds: int = MAX_TOOL_ROUNDS,
    tool_spec: dict[str, Any] = TOOL_SPEC,
    execute: ToolExecutor | None = None,
    on_tool_call: ToolCallback | None = None,
) -> ToolRun:
    """Gọi model, chạy các lần gọi công cụ, lặp đến khi model trả lời bằng chữ.

    Lượt cuối (sau max_rounds lượt có gọi công cụ) đặt tool_choice="none" để buộc trả lời.
    Phản hồi rỗng được thử lại một lần kèm EMPTY_RETRY_PROMPT.
    tool_spec/execute: mặc định là query_table trên Document; bộ đánh giá thay bằng công cụ
    đối chứng (truy vấn trên bảng pandas đọc thô) để so trên cùng một vòng lặp.
    on_tool_call: gọi sau mỗi lần chạy công cụ (máy chủ JSON-RPC báo tiến độ; ngoại lệ ném ra
    từ đây, ví dụ khi request bị hủy, dừng vòng lặp).
    """
    if execute is None:

        def execute(name: str, arguments: str | dict) -> dict:
            return execute_call(document, name, arguments)

    msgs = list(messages)
    run = ToolRun(text="")
    round_no = 0
    retried_empty = False
    while True:
        choice = "auto" if round_no < max_rounds else "none"
        response = call_model(msgs, [tool_spec], choice)
        tin, tout = _usage(response)
        run.input_tokens += tin
        run.output_tokens += tout
        choices = _get(response, "choices") or []
        message = _get(choices[0], "message") if choices else None
        tool_calls = (_get(message, "tool_calls") or []) if message is not None else []
        if not tool_calls or choice == "none":
            text = (_get(message, "content") or "") if message is not None else ""
            if text.strip() or retried_empty:
                run.text = text
                return run
            # Phản hồi rỗng (Gemini: lời gọi hàm hỏng, hoặc lượt buộc trả lời bị bỏ trống):
            # thử lại MỘT lần, kèm lời nhắc trả lời bằng chữ dựa trên những gì đã có
            retried_empty = True
            msgs.append({"role": "user", "content": EMPTY_RETRY_PROMPT})
            if run.calls:
                round_no = max_rounds  # đã có kết quả công cụ: buộc trả lời
            continue
        round_no += 1
        msgs.append(_message_dict(message))
        for tc in tool_calls:
            fn = _get(tc, "function")
            name, arguments = _get(fn, "name") or "", _get(fn, "arguments") or "{}"
            result = execute(name, arguments)
            logger.debug("query_table %s -> %s", arguments, str(result)[:200])
            run.calls.append({"args": arguments, "result": result})
            if on_tool_call is not None:
                on_tool_call(run.calls[-1])
            content = json.dumps(result, ensure_ascii=False, default=str)
            if len(content) > MAX_RESULT_CHARS:
                content = (
                    content[:MAX_RESULT_CHARS] + "…(kết quả bị cắt; hãy thêm limit)"
                )
            msgs.append(
                {
                    "role": "tool",
                    "tool_call_id": _get(tc, "id"),
                    "name": name,
                    "content": content,
                }
            )
    return run
