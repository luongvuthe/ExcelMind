"""Bước 3 của pipeline: làm phẳng bảng (ô gộp, tiêu đề nhiều tầng).

Dùng: flatten_region(sheet, region) hoặc flatten_sheet(sheet, regions).
"""

from __future__ import annotations

from .flatten import flatten_region, flatten_sheet
from .headers import detect_header_rows, detect_title, flatten_header, make_unique
from .merges import MergeMap, fill_data_rows
from .models import FlatTable

__all__ = [
    "FlatTable",
    "MergeMap",
    "detect_header_rows",
    "detect_title",
    "fill_data_rows",
    "flatten_header",
    "flatten_region",
    "flatten_sheet",
    "make_unique",
]
