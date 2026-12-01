"""Bước 4 của pipeline: xuất Document ra Markdown kèm schema.

Dùng: render_markdown(doc, max_rows) với doc là kết quả của excel2md.pipeline.convert().
"""

from __future__ import annotations

from .markdown import escape_cell, format_number, format_value, render_markdown
from .models import (
    DEFAULT_MAX_ROWS,
    HEAD_ROWS,
    TAIL_ROWS,
    ConvertOptions,
    Document,
    SheetDoc,
)

__all__ = [
    "DEFAULT_MAX_ROWS",
    "HEAD_ROWS",
    "TAIL_ROWS",
    "ConvertOptions",
    "Document",
    "SheetDoc",
    "escape_cell",
    "format_number",
    "format_value",
    "render_markdown",
]
