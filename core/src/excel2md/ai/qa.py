"""Hỏi đáp AI trên Document qua LiteLLM, có hoặc không streaming.

Dùng:
    answer = ask(doc, "Tổng lương là bao nhiêu?", model="gemini/gemini-2.5-flash")
    stream = ask(doc, "...", model=..., stream=True)
    for chunk in stream: ...          # từng đoạn chữ
    stream.answer                     # Answer đầy đủ sau khi lặp xong
"""

from __future__ import annotations

import logging
import time
from collections.abc import Iterator
from dataclasses import dataclass
from typing import Any

from excel2md.export import DEFAULT_MAX_ROWS, Document

from .config import DEFAULT_TOKEN_BUDGET, AIError, import_litellm
from .context import Context, TokenCounter, build_context, make_token_counter
from .prompts import build_messages

logger = logging.getLogger(__name__)

# Nhiệt độ thấp để câu trả lời ổn định, bám dữ liệu
DEFAULT_TEMPERATURE = 0.0

# Tên lớp ngoại lệ của LiteLLM -> thông báo tiếng Việt
_ERROR_MESSAGES = {
    "AuthenticationError": "API key không hợp lệ hoặc chưa đặt (kiểm tra file .env).",
    "PermissionDeniedError": "API key không có quyền dùng model này.",
    "NotFoundError": "Không tìm thấy model. Kiểm tra tên model (ví dụ gemini/gemini-2.5-flash).",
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


def to_ai_error(exc: Exception) -> AIError:
    """Đổi lỗi của LiteLLM thành AIError tiếng Việt (theo tên lớp, kể cả lớp cha)."""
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
) -> Answer | AnswerStream:
    """Hỏi model về Document.

    stream=False: trả Answer (câu trả lời, số token vào/ra, thời gian).
    stream=True: trả AnswerStream (generator các đoạn chữ; .answer có sau khi lặp xong).
    Lỗi gọi model được đổi thành AIError với thông báo tiếng Việt.
    """
    if not question.strip():
        raise AIError("Câu hỏi đang trống.")
    if count_tokens is None:
        count_tokens = make_token_counter(model)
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
    messages = build_messages(context.text, question)
    litellm = import_litellm()
    kwargs: dict[str, Any] = {
        "model": model,
        "messages": messages,
        "temperature": DEFAULT_TEMPERATURE,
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
