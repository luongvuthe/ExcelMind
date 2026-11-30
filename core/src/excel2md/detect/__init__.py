"""Bước 2 của pipeline: phát hiện vùng bảng và vùng mô tả trên mỗi sheet.

Dùng: detect_regions(sheet) hoặc detect_workbook(wb).
"""

from __future__ import annotations

from .classify import classify_region, region_text
from .grid import build_occupancy
from .models import Region, RegionKind
from .regions import (
    DEFAULT_MIN_BLANK_ROWS,
    detect_regions,
    detect_workbook,
    find_boxes,
    merge_overlapping,
)

__all__ = [
    "DEFAULT_MIN_BLANK_ROWS",
    "Region",
    "RegionKind",
    "build_occupancy",
    "classify_region",
    "detect_regions",
    "detect_workbook",
    "find_boxes",
    "merge_overlapping",
    "region_text",
]
