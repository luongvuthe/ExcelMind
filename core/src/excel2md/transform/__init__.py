"""Bước 3 của pipeline: làm phẳng bảng (ô gộp, tiêu đề nhiều tầng) rồi làm sạch.

Dùng: flatten_region(sheet, region) hoặc flatten_sheet(sheet, regions), sau đó
clean_table(flat, sheet) hoặc clean_tables(flats, sheet).
"""

from __future__ import annotations

from .clean import clean_table, clean_tables
from .flatten import flatten_region, flatten_sheet
from .headers import detect_header_rows, detect_title, flatten_header, make_unique
from .merges import MergeMap, fill_data_rows
from .models import CleanTable, ColumnInfo, ColumnKind, ColumnStats, FlatTable

__all__ = [
    "CleanTable",
    "ColumnInfo",
    "ColumnKind",
    "ColumnStats",
    "FlatTable",
    "MergeMap",
    "clean_table",
    "clean_tables",
    "detect_header_rows",
    "detect_title",
    "fill_data_rows",
    "flatten_header",
    "flatten_region",
    "flatten_sheet",
    "make_unique",
]
