"""Đọc .xlsx/.xlsm bằng openpyxl.

Mở file 2 lần: data_only=False để lấy công thức, data_only=True để lấy giá trị đã tính
sẵn (cache) mà Excel lưu trong file.
"""

from __future__ import annotations

import datetime as dt
import logging
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.worksheet import Worksheet

from .errors import (
    ReaderError,
    corrupt_error,
    is_encrypted_ooxml,
    is_ole,
    password_error,
)
from .models import Cell, CellType, Sheet, Workbook, compute_bounds, has_content

logger = logging.getLogger(__name__)

# Số địa chỉ ô ví dụ in trong cảnh báo thiếu giá trị cache
MAX_EXAMPLE_REFS = 5


def read_xlsx(path: Path) -> Workbook:
    """Đọc file .xlsx thành Workbook."""
    _check_container(path)
    wb_formula = _load(path, data_only=False)
    wb_value = _load(path, data_only=True)

    result = Workbook(path=path)
    for ws_f in wb_formula.worksheets:
        if not isinstance(ws_f, Worksheet):
            result.warnings.append(
                f"Bỏ qua sheet biểu đồ '{ws_f.title}' (không có ô dữ liệu)."
            )
            continue
        ws_v = wb_value[ws_f.title]
        sheet, missing_refs = _read_sheet(ws_f, ws_v)
        result.sheets.append(sheet)
        if missing_refs:
            examples = ", ".join(missing_refs[:MAX_EXAMPLE_REFS])
            more = ", ..." if len(missing_refs) > MAX_EXAMPLE_REFS else ""
            msg = (
                f"Sheet '{sheet.name}': {len(missing_refs)} ô công thức chưa có giá trị "
                f"tính sẵn ({examples}{more}). File có thể chưa từng được lưu bằng Excel; "
                "mở và lưu lại bằng Excel để có kết quả."
            )
            result.warnings.append(msg)
            logger.warning(msg)
    return result


def _check_container(path: Path) -> None:
    """Phân biệt file có mật khẩu, file .xls đặt nhầm đuôi và file hỏng trước khi mở."""
    if zipfile.is_zipfile(path):
        return
    if is_encrypted_ooxml(path):
        raise password_error(path)
    if is_ole(path):
        raise ReaderError(
            f"File '{path.name}' thực chất là định dạng Excel cũ (.xls). "
            "Hãy đổi đuôi thành .xls hoặc lưu lại dưới dạng .xlsx."
        )
    raise corrupt_error(path, "Excel (.xlsx)")


def _load(path: Path, data_only: bool) -> openpyxl.Workbook:
    try:
        return openpyxl.load_workbook(path, data_only=data_only)
    except (
        InvalidFileException,
        zipfile.BadZipFile,
        KeyError,
        OSError,
        ValueError,
    ) as e:
        logger.debug("openpyxl không mở được %s", path, exc_info=True)
        raise corrupt_error(path, "Excel (.xlsx)") from e


def _read_sheet(ws_f: Worksheet, ws_v: Worksheet) -> tuple[Sheet, list[str]]:
    """Đọc một sheet; trả về Sheet và danh sách ô công thức thiếu giá trị cache.

    Không dùng ws.max_row/iter_rows vì kích thước sheet hay bị phình do định dạng ô trống.
    ws._cells chỉ chứa các ô thực sự có trong XML, ta lọc tiếp những ô có giá trị.
    """
    cells: dict[tuple[int, int], Cell] = {}
    missing_refs: list[str] = []
    value_cells = ws_v._cells

    for (row, col), c_f in sorted(ws_f._cells.items()):
        formula = _formula_text(c_f.value)
        if formula is None and not has_content(c_f.value):
            continue
        c_v = value_cells.get((row, col))
        value = c_v.value if c_v is not None else None
        value_missing = formula is not None and value is None
        cell = Cell(
            row=row,
            col=col,
            value=value,
            formula=formula,
            number_format=c_f.number_format or "General",
            data_type=_cell_type(value, c_v.data_type if c_v is not None else None),
            value_missing=value_missing,
        )
        cells[(row, col)] = cell
        if value_missing:
            missing_refs.append(cell.ref)

    merged = [
        (r.min_row, r.min_col, r.max_row, r.max_col) for r in ws_f.merged_cells.ranges
    ]
    merged.sort()
    n_rows, n_cols = compute_bounds(cells, merged)
    sheet = Sheet(
        name=ws_f.title,
        hidden=ws_f.sheet_state != "visible",
        n_rows=n_rows,
        n_cols=n_cols,
        cells=cells,
        merged_ranges=merged,
    )
    return sheet, missing_refs


def _formula_text(raw: Any) -> str | None:
    """Lấy chuỗi công thức (có dấu '=') từ giá trị đọc ở chế độ data_only=False."""
    if isinstance(raw, ArrayFormula):
        text = raw.text or ""
        return text if text.startswith("=") else f"={text}"
    if isinstance(raw, DataTableFormula):
        return "=TABLE()"
    if isinstance(raw, str) and raw.startswith("=") and len(raw) > 1:
        return raw
    return None


def _cell_type(value: Any, openpyxl_type: str | None) -> CellType:
    if value is None:
        return "unknown"
    if openpyxl_type == "e":
        return "error"
    if isinstance(value, bool):
        return "bool"
    if isinstance(value, (int, float)):
        return "number"
    if isinstance(value, (dt.datetime, dt.date, dt.time, dt.timedelta)):
        return "date"
    return "string"
