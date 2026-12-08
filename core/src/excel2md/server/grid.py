"""Lưới ô gốc của một sheet cho webview: giá trị, chữ hiển thị gần đúng, kiểu, ô gộp, vùng bảng.

Chữ hiển thị (text) mô phỏng đơn giản định dạng số của Excel theo kiểu Việt Nam: phân cách
hàng nghìn ".", thập phân ",", phần trăm, ngày dd/mm/yyyy. Không mô phỏng đủ mọi mã định dạng
(ký hiệu tiền, màu, điều kiện bị bỏ qua).
"""

from __future__ import annotations

import datetime as dt
import math
import re
from typing import Any

from openpyxl.utils import get_column_letter

from excel2md.detect import DEFAULT_MIN_BLANK_ROWS, detect_regions
from excel2md.reader import Cell, Sheet, Workbook

DEFAULT_GRID_ROWS = 200
DEFAULT_GRID_COLS = 50
MAX_GRID_ROWS = 5000
MAX_GRID_COLS = 500

THOUSANDS_SEP = "."
DECIMAL_SEP = ","
# Số chữ số có nghĩa khi định dạng General
GENERAL_DIGITS = 11

_QUOTED = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.')


def _range_ref(min_row: int, min_col: int, max_row: int, max_col: int) -> str:
    start = f"{get_column_letter(min_col)}{min_row}"
    if (min_row, min_col) == (max_row, max_col):
        return start
    return f"{start}:{get_column_letter(max_col)}{max_row}"


def _group(digits: str) -> str:
    """Chèn dấu phân cách hàng nghìn vào phần nguyên (không dấu)."""
    out = []
    for i, ch in enumerate(reversed(digits)):
        if i and i % 3 == 0:
            out.append(THOUSANDS_SEP)
        out.append(ch)
    return "".join(reversed(out))


def _format_fixed(value: float, decimals: int, thousands: bool) -> str:
    text = f"{abs(value):.{decimals}f}"
    int_part, _, frac = text.partition(".")
    if thousands:
        int_part = _group(int_part)
    sign = "-" if value < 0 and float(text) != 0 else ""
    return sign + int_part + (DECIMAL_SEP + frac if frac else "")


def _format_general(value: float) -> str:
    if float(value).is_integer() and abs(value) < 1e15:
        return str(int(value))
    text = f"{value:.{GENERAL_DIGITS}g}"
    return text.replace(".", DECIMAL_SEP)


def format_number(value: float, number_format: str) -> str:
    """Chữ hiển thị gần đúng của một số theo number_format của Excel."""
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    fmt = _QUOTED.sub("", number_format.split(";")[0]).strip()
    if not fmt or fmt.lower() == "general" or not any(ch in fmt for ch in "0#?"):
        return _format_general(value)
    percent = "%" in fmt
    if percent:
        value = value * 100
    decimals = 0
    if "." in fmt:
        tail = fmt.split(".", 1)[1]
        decimals = len(re.match(r"[0#?]*", tail).group(0))  # type: ignore[union-attr]
    text = _format_fixed(value, decimals, thousands="," in fmt)
    return text + ("%" if percent else "")


def display_text(cell: Cell) -> str:
    """Chữ hiển thị gần đúng của ô."""
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0, 0):
            return value.strftime("%d/%m/%Y")
        return value.strftime("%d/%m/%Y %H:%M")
    if isinstance(value, dt.date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, dt.time):
        return value.strftime("%H:%M")
    if isinstance(value, (int, float)):
        return format_number(value, cell.number_format or "General")
    return str(value)


def json_value(value: Any) -> Any:
    """Giá trị gửi qua JSON: ngày/giờ thành chuỗi ISO, số không hữu hạn thành chuỗi."""
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    return str(value)


def find_sheet(workbook: Workbook, sheet: str | int | None) -> Sheet:
    """Sheet theo tên hoặc chỉ số (0 là sheet đầu); None là sheet đầu tiên. KeyError nếu không có."""
    if not workbook.sheets:
        raise KeyError("File không có sheet nào.")
    if sheet is None:
        return workbook.sheets[0]
    if isinstance(sheet, int):
        if 0 <= sheet < len(workbook.sheets):
            return workbook.sheets[sheet]
        raise KeyError(f"Không có sheet số {sheet}.")
    return workbook.sheet(sheet)


def sheet_grid(
    workbook: Workbook,
    sheet_ref: str | int | None,
    max_rows: int = DEFAULT_GRID_ROWS,
    max_cols: int = DEFAULT_GRID_COLS,
    start_row: int = 1,
) -> dict[str, Any]:
    """Lưới ô của sheet: ô có dữ liệu ở dòng start_row..start_row+max_rows-1 và cột <= max_cols,
    ô gộp giao với cửa sổ đó (giữ tọa độ gốc, có thể thò ra ngoài cửa sổ) kèm ô góc của chúng
    (kể cả khi nằm phía trên cửa sổ), vùng bảng của cả sheet."""
    sheet = find_sheet(workbook, sheet_ref)
    end_row = start_row + max_rows - 1
    merged_ranges = [
        m
        for m in sheet.merged_ranges
        if m[0] <= end_row and m[2] >= start_row and m[1] <= max_cols
    ]
    # Ô góc của ô gộp bắt đầu phía trên cửa sổ vẫn được gửi để hiện giá trị
    anchors = {(m[0], m[1]) for m in merged_ranges if m[0] < start_row}
    cells = []
    for (r, c), cell in sheet.cells.items():
        inside = start_row <= r <= end_row and c <= max_cols
        if not inside and (r, c) not in anchors:
            continue
        item: dict[str, Any] = {
            "row": r,
            "col": c,
            "ref": cell.ref,
            "value": json_value(cell.value),
            "text": display_text(cell),
            "type": cell.data_type,
        }
        if cell.formula:
            item["formula"] = cell.formula
        if cell.number_format and cell.number_format != "General":
            item["number_format"] = cell.number_format
        cells.append(item)
    merged = [
        {
            "ref": _range_ref(*m),
            "min_row": m[0],
            "min_col": m[1],
            "max_row": m[2],
            "max_col": m[3],
        }
        for m in merged_ranges
    ]
    regions = [
        {
            "kind": region.kind.value,
            "ref": region.ref,
            "min_row": region.min_row,
            "min_col": region.min_col,
            "max_row": region.max_row,
            "max_col": region.max_col,
        }
        for region in detect_regions(sheet, DEFAULT_MIN_BLANK_ROWS)
    ]
    return {
        "sheet": sheet.name,
        "hidden": sheet.hidden,
        "sheets": [{"name": s.name, "hidden": s.hidden} for s in workbook.sheets],
        "n_rows": sheet.n_rows,
        "n_cols": sheet.n_cols,
        "start_row": start_row,
        "max_rows": max_rows,
        "max_cols": max_cols,
        "truncated": start_row > 1 or sheet.n_rows > end_row or sheet.n_cols > max_cols,
        "cells": cells,
        "merged": merged,
        "regions": regions,
    }
