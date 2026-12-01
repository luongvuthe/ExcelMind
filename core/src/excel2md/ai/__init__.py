"""Bước 5 của pipeline: hỏi đáp AI trên Document qua LiteLLM.

Dùng: ask(doc, question, model, stream) với doc là kết quả của excel2md.pipeline.convert().
LiteLLM chỉ được import khi thật sự gọi model hoặc đếm token (import mất vài giây).
"""

from __future__ import annotations

from .config import (
    BUDGET_ENV,
    DEFAULT_TOKEN_BUDGET,
    MODEL_ENV,
    AIConfig,
    AIError,
    load_config,
)
from .context import Context, build_context, extract_keywords, make_token_counter
from .prompts import SYSTEM_PROMPT, build_messages
from .qa import Answer, AnswerStream, ask

__all__ = [
    "BUDGET_ENV",
    "DEFAULT_TOKEN_BUDGET",
    "MODEL_ENV",
    "SYSTEM_PROMPT",
    "AIConfig",
    "AIError",
    "Answer",
    "AnswerStream",
    "Context",
    "ask",
    "build_context",
    "build_messages",
    "extract_keywords",
    "load_config",
    "make_token_counter",
]
