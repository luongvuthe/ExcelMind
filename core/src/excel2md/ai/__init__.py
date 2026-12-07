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
from .context import (
    Context,
    build_context,
    build_tool_context,
    extract_keywords,
    make_token_counter,
)
from .prompts import SYSTEM_PROMPT, build_messages
from .qa import Answer, AnswerStream, ask
from .query import TOOL_SPEC, run_query
from .tools import TOOLS_PROMPT, ToolRun, run_tool_loop

__all__ = [
    "BUDGET_ENV",
    "DEFAULT_TOKEN_BUDGET",
    "MODEL_ENV",
    "SYSTEM_PROMPT",
    "TOOLS_PROMPT",
    "TOOL_SPEC",
    "AIConfig",
    "AIError",
    "Answer",
    "AnswerStream",
    "Context",
    "ToolRun",
    "ask",
    "build_context",
    "build_messages",
    "build_tool_context",
    "extract_keywords",
    "load_config",
    "make_token_counter",
    "run_query",
    "run_tool_loop",
]
