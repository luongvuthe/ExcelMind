"""Hỏi đáp AI trên Document qua LiteLLM, có hoặc không streaming.

Dùng:
    answer = ask(doc, "Tổng lương là bao nhiêu?", model="gemini/gemini-3.5-flash-lite")
    stream = ask(doc, "...", model=..., stream=True)
    for chunk in stream: ...          # từng đoạn chữ
    stream.answer                     # Answer đầy đủ sau khi lặp xong
"""

from __future__ import annotations

import logging
import time
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import dataclass, field
from typing import Any

from excel2md.export import DEFAULT_MAX_ROWS, Document

from .config import DEFAULT_TOKEN_BUDGET, AIError, import_litellm
from .context import (
    Context,
    TokenCounter,
    build_context,
    build_tool_context,
    make_token_counter,
)
from .prompts import build_messages
from .tools import TOOLS_PROMPT, ToolCallback, run_tool_loop

logger = logging.getLogger(__name__)

# Nhiệt độ thấp để câu trả lời ổn định, bám dữ liệu
DEFAULT_TEMPERATURE = 0.0

# Tên lớp ngoại lệ của LiteLLM -> thông báo tiếng Việt
_ERROR_MESSAGES = {
    "AuthenticationError": "API key không hợp lệ hoặc chưa đặt (kiểm tra file .env).",
    "PermissionDeniedError": "API key không có quyền dùng model này.",
    "NotFoundError": "Không tìm thấy model. Kiểm tra tên model (ví dụ gemini/gemini-3.5-flash-lite).",
    "RateLimitError": "Vượt giới hạn số lần gọi hoặc hết hạn mức của API. Thử lại sau.",
    "ContextWindowExceededError": (
        "Ngữ cảnh quá dài so với model. Giảm ngân sách token (EXCEL2MD_TOKEN_BUDGET)."
    ),
    "Timeout": "Hết thời gian chờ phản hồi từ model.",
    "APIConnectionError": "Không kết nối được tới dịch vụ AI (kiểm tra mạng hoặc Ollama).",
    "ServiceUnavailableError": "Dịch vụ AI đang tạm ngừng. Thử lại sau.",
    "InternalServerError": "Dịch vụ AI gặp lỗi nội bộ. Thử lại sau.",
    "BadRequestError": "Yêu cầu gửi tới model không hợp lệ (kiểm tra tên model và API key).",
}

# Lỗi xác thực: AIError.kind = "auth"
AUTH_ERROR_KIND = "auth"
_AUTH_ERRORS = {"AuthenticationError", "PermissionDeniedError"}
# Gemini báo key sai bằng lỗi 400 (BadRequestError) kèm các chữ này; thiếu key cũng có thể là ValueError
_AUTH_MARKERS = (
    "api key not valid",
    "api_key_invalid",
    "missing api key",
    "api key is missing",
)


@dataclass
class Answer:
    """Kết quả một lần hỏi."""

    text: str
    model: str
    input_tokens: int
    output_tokens: int
    # Thời gian từ lúc gửi yêu cầu đến khi nhận xong câu trả lời (giây)
    elapsed: float
    context: Context
    # Các lần gọi công cụ query_table (chỉ khi tools=True): {"args", "result"}
    tool_calls: list[dict[str, Any]] = field(default_factory=list)


def _is_auth_error(exc: Exception) -> bool:
    """Lỗi do API key: theo tên lớp, hoặc nội dung lỗi nhắc tới API key (Gemini trả 400)."""
    names = {cls.__name__ for cls in type(exc).__mro__}
    if names & _AUTH_ERRORS:
        return True
    text = str(exc).lower()
    return any(marker in text for marker in _AUTH_MARKERS)


def to_ai_error(exc: Exception) -> AIError:
    """Đổi lỗi của LiteLLM thành AIError tiếng Việt (theo tên lớp, kể cả lớp cha).

    Lỗi do API key có kind="auth" (giao diện hiện nút Đặt API key); nội dung lỗi gốc không
    được đưa ra ngoài vì có thể chứa key.
    """
    if _is_auth_error(exc):
        names = {cls.__name__ for cls in type(exc).__mro__}
        key = (
            "PermissionDeniedError"
            if "PermissionDeniedError" in names
            else "AuthenticationError"
        )
        return AIError(_ERROR_MESSAGES[key], kind=AUTH_ERROR_KIND)
    for cls in type(exc).__mro__:
        message = _ERROR_MESSAGES.get(cls.__name__)
        if message:
            return AIError(message)
    return AIError(f"Gọi model AI thất bại ({type(exc).__name__}).")


def _get(obj: Any, name: str) -> Any:
    """Đọc thuộc tính của đối tượng LiteLLM hoặc dict."""
    if isinstance(obj, dict):
        return obj.get(name)
    return getattr(obj, name, None)


def _usage(response: Any) -> tuple[int | None, int | None]:
    usage = _get(response, "usage")
    if usage is None:
        return None, None
    return _get(usage, "prompt_tokens"), _get(usage, "completion_tokens")


def _message_text(response: Any) -> str:
    choices = _get(response, "choices") or []
    if not choices:
        return ""
    message = _get(choices[0], "message")
    return (_get(message, "content") if message is not None else None) or ""


def _delta_text(chunk: Any) -> str:
    choices = _get(chunk, "choices") or []
    if not choices:
        return ""
    delta = _get(choices[0], "delta")
    return (_get(delta, "content") if delta is not None else None) or ""


class AnswerStream:
    """Câu trả lời dạng streaming: lặp để nhận từng đoạn chữ; xong thì đọc .answer."""

    def __init__(
        self,
        chunks: Iterator[Any],
        model: str,
        context: Context,
        messages: list[dict[str, str]],
        count_tokens: TokenCounter,
        started: float,
    ) -> None:
        self._chunks = chunks
        self._model = model
        self._context = context
        self._messages = messages
        self._count = count_tokens
        self._started = started
        self.answer: Answer | None = None

    def __iter__(self) -> Iterator[str]:
        parts: list[str] = []
        prompt_tokens = completion_tokens = None
        try:
            for chunk in self._chunks:
                p, c = _usage(chunk)
                prompt_tokens = p if p is not None else prompt_tokens
                completion_tokens = c if c is not None else completion_tokens
                text = _delta_text(chunk)
                if text:
                    parts.append(text)
                    yield text
        except AIError:
            raise
        except Exception as e:
            logger.debug("Lỗi khi nhận streaming", exc_info=True)
            raise to_ai_error(e) from None
        text = "".join(parts)
        if prompt_tokens is None:
            prompt_tokens = _count_messages(self._count, self._messages)
        if completion_tokens is None:
            completion_tokens = self._count(text) if text else 0
        self.answer = Answer(
            text=text,
            model=self._model,
            input_tokens=int(prompt_tokens),
            output_tokens=int(completion_tokens),
            elapsed=time.perf_counter() - self._started,
            context=self._context,
        )


def _ask_with_tools(
    litellm: Any,
    document: Document,
    messages: list[dict[str, str]],
    model: str,
    context: Context,
    on_tool_call: ToolCallback | None = None,
) -> Answer:
    msgs: list[dict[str, Any]] = [dict(m) for m in messages]
    msgs[0]["content"] += "\n" + TOOLS_PROMPT

    def call(m: list[dict[str, Any]], tool_specs: list[dict], choice: str) -> Any:
        try:
            return litellm.completion(
                model=model,
                messages=m,
                tools=tool_specs,
                tool_choice=choice,
                temperature=DEFAULT_TEMPERATURE,
                allowed_openai_params=["temperature"],
            )
        except Exception as e:
            logger.debug("Lỗi gọi model %s", model, exc_info=True)
            raise to_ai_error(e) from None

    started = time.perf_counter()
    run = run_tool_loop(document, msgs, call, on_tool_call=on_tool_call)
    return Answer(
        text=run.text,
        model=model,
        input_tokens=run.input_tokens,
        output_tokens=run.output_tokens,
        elapsed=time.perf_counter() - started,
        context=context,
        tool_calls=run.calls,
    )


def _count_messages(count: TokenCounter, messages: list[dict[str, str]]) -> int:
    return sum(count(m["content"]) for m in messages)


def ask(
    document: Document,
    question: str,
    model: str,
    stream: bool = False,
    token_budget: int = DEFAULT_TOKEN_BUDGET,
    max_rows: int = DEFAULT_MAX_ROWS,
    count_tokens: TokenCounter | None = None,
    tools: bool = False,
    on_tool_call: ToolCallback | None = None,
    history: Sequence[Mapping[str, Any]] | None = None,
) -> Answer | AnswerStream:
    """Hỏi model về Document.

    stream=False: trả Answer (câu trả lời, số token vào/ra, thời gian).
    stream=True: trả AnswerStream (generator các đoạn chữ; .answer có sau khi lặp xong).
    tools=True: AI được gọi công cụ query_table (đếm/tổng/lọc chạy bằng Python trên dữ liệu
    đã làm sạch) với ngữ cảnh gọn (build_tool_context: Cấu trúc + dòng mẫu, không cần
    token_budget/max_rows); luôn trả Answer (không streaming), Answer.tool_calls ghi các lần gọi.
    on_tool_call (chỉ khi tools=True): gọi sau mỗi lần chạy query_table với {"args", "result"}.
    history: các lượt hỏi đáp trước [{"question", "answer"}] (chỉ phần chữ), đưa vào messages
    giữa system và câu hỏi cuối; None/rỗng thì messages giống hệt khi không có hội thoại.
    Lỗi gọi model được đổi thành AIError với thông báo tiếng Việt.
    """
    if not question.strip():
        raise AIError("Câu hỏi đang trống.")
    if count_tokens is None:
        count_tokens = make_token_counter(model)
    if tools:
        # Có công cụ: ngữ cảnh gọn (Cấu trúc + dòng mẫu), dữ liệu đọc qua query_table
        context = build_tool_context(document, question, count_tokens)
        messages = build_messages(context.text, question, history)
        return _ask_with_tools(
            import_litellm(), document, messages, model, context, on_tool_call
        )
    context = build_context(
        document, question, count_tokens, token_budget=token_budget, max_rows=max_rows
    )
    if context.truncated:
        logger.info(
            "Ngữ cảnh rút gọn: %d token; đủ %s; một phần %s; lược %s",
            context.tokens,
            context.full_tables,
            context.partial_tables,
            context.omitted_tables,
        )
    messages = build_messages(context.text, question, history)
    litellm = import_litellm()
    kwargs: dict[str, Any] = {
        "model": model,
        "messages": messages,
        "temperature": DEFAULT_TEMPERATURE,
        # LiteLLM chặn temperature với một số model mới (Gemini 3.x) dù API vẫn nhận
        "allowed_openai_params": ["temperature"],
    }
    if stream:
        kwargs |= {"stream": True, "stream_options": {"include_usage": True}}

    started = time.perf_counter()
    try:
        response = litellm.completion(**kwargs)
    except Exception as e:
        logger.debug("Lỗi gọi model %s", model, exc_info=True)
        raise to_ai_error(e) from None

    if stream:
        return AnswerStream(
            iter(response), model, context, messages, count_tokens, started
        )

    text = _message_text(response)
    prompt_tokens, completion_tokens = _usage(response)
    if prompt_tokens is None:
        prompt_tokens = _count_messages(count_tokens, messages)
    if completion_tokens is None:
        completion_tokens = count_tokens(text) if text else 0
    return Answer(
        text=text,
        model=model,
        input_tokens=int(prompt_tokens),
        output_tokens=int(completion_tokens),
        elapsed=time.perf_counter() - started,
        context=context,
    )
