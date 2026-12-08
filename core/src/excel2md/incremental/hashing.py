"""Hash và bản chụp giá trị ô của từng sheet (P10: theo dõi file, cập nhật từng phần).

Hash tính từ: tên sheet, trạng thái ẩn, giá trị + kiểu + công thức + định dạng số của mọi ô có
dữ liệu, các vùng ô gộp. Hai sheet cùng hash thì kết quả xử lý (SheetDoc) giống nhau, dùng lại được.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
from typing import Any

from excel2md.reader import Sheet, Workbook


def value_text(value: Any) -> str:
    """Giá trị ô dạng chữ ổn định (dùng cho hash và bản chụp): số nguyên không có '.0',
    ngày giờ ISO, bool TRUE/FALSE, None là chuỗi rỗng."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    return str(value)


def sheet_hash(sheet: Sheet) -> str:
    """sha256 (hex) của nội dung sheet; không phụ thuộc thứ tự lưu ô trong file."""
    cells = [
        [r, c, cell.data_type, value_text(cell.value), cell.formula, cell.number_format]
        for (r, c), cell in sorted(sheet.cells.items())
    ]
    payload = {
        "name": sheet.name,
        "hidden": sheet.hidden,
        "cells": cells,
        "merged": sorted(list(m) for m in sheet.merged_ranges),
    }
    data = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(data.encode("utf-8")).hexdigest()


def workbook_hashes(wb: Workbook) -> dict[str, str]:
    """Tên sheet -> hash, giữ thứ tự sheet trong file."""
    return {s.name: sheet_hash(s) for s in wb.sheets}


def sheet_snapshot(sheet: Sheet) -> dict[str, str]:
    """Bản chụp giá trị: địa chỉ A1 -> giá trị dạng chữ (ô công thức thiếu cache là "")."""
    return {cell.ref: value_text(cell.value) for _, cell in sorted(sheet.cells.items())}
