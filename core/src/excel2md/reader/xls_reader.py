"""Đọc .xls (Excel 97-2003) bằng xlrd.

xlrd 2.x không đọc được công thức, chỉ có giá trị đã tính sẵn; formula luôn là None.
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import xlrd
from xlrd.sheet import Sheet as XlrdSheet

from .errors import ReaderError, corrupt_error, password_error
from .models import (
    Cell,
    CellType,
    MergedRange,
    Sheet,
    Workbook,
    compute_bounds,
    has_content,
)

logger = logging.getLogger(__name__)

NO_FORMULA_WARNING = (
    "File .xls: chỉ đọc được giá trị, không đọc được công thức. "
    "Lưu lại dưới dạng .xlsx nếu cần thông tin công thức."
)


def read_xls(path: Path) -> Workbook:
    """Đọc file .xls thành Workbook."""
    try:
        book = xlrd.open_workbook(str(path), formatting_info=True, on_demand=True)
    except xlrd.XLRDError as e:
        text = str(e).lower()
        if "encrypted" in text:
            raise password_error(path) from e
        if "xlsx" in text:
            raise ReaderError(
                f"File '{path.name}' có đuôi .xls nhưng nội dung là .xlsx. "
                "Hãy đổi đuôi thành .xlsx."
            ) from e
        logger.debug("xlrd không mở được %s", path, exc_info=True)
        raise corrupt_error(path, "Excel (.xls)") from e
    except Exception as e:  # xlrd ném nhiều loại lỗi khác nhau khi file hỏng
        logger.debug("xlrd không mở được %s", path, exc_info=True)
        raise corrupt_error(path, "Excel (.xls)") from e

    try:
        result = Workbook(path=path)
        for idx in range(book.nsheets):
            xs = book.sheet_by_index(idx)
            result.sheets.append(_read_sheet(book, xs))
            book.unload_sheet(idx)
    finally:
        book.release_resources()

    if any(s.cells for s in result.sheets):
        result.warnings.append(NO_FORMULA_WARNING)
    return result


def convert_merged(rlo: int, rhi: int, clo: int, chi: int) -> MergedRange:
    """xlrd dùng chỉ số từ 0, đầu cuối không tính; đổi sang (min_row, min_col, max_row, max_col) từ 1."""
    return (rlo + 1, clo + 1, rhi, chi)


def _read_sheet(book: xlrd.Book, xs: XlrdSheet) -> Sheet:
    cells: dict[tuple[int, int], Cell] = {}
    for r in range(xs.nrows):
        for c in range(xs.row_len(r)):
            ctype = xs.cell_type(r, c)
            if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                continue
            raw = xs.cell_value(r, c)
            value, data_type = _convert_value(book, ctype, raw)
            if not has_content(value):
                continue
            cells[(r + 1, c + 1)] = Cell(
                row=r + 1,
                col=c + 1,
                value=value,
                number_format=_number_format(book, xs, r, c),
                data_type=data_type,
            )

    merged = sorted(convert_merged(*m) for m in xs.merged_cells)
    n_rows, n_cols = compute_bounds(cells, merged)
    return Sheet(
        name=xs.name,
        hidden=xs.visibility != 0,
        n_rows=n_rows,
        n_cols=n_cols,
        cells=cells,
        merged_ranges=merged,
    )


def _convert_value(book: xlrd.Book, ctype: int, raw: Any) -> tuple[Any, CellType]:
    if ctype == xlrd.XL_CELL_NUMBER:
        # .xls lưu mọi số dạng float; số nguyên đổi về int cho giống openpyxl
        if isinstance(raw, float) and raw.is_integer():
            return int(raw), "number"
        return raw, "number"
    if ctype == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate.xldate_as_datetime(raw, book.datemode), "date"
        except (xlrd.xldate.XLDateError, ValueError, OverflowError):
            return raw, "number"
    if ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(raw), "bool"
    if ctype == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(raw, "#ERR"), "error"
    return raw, "string"


def _number_format(book: xlrd.Book, xs: XlrdSheet, r: int, c: int) -> str:
    try:
        xf = book.xf_list[xs.cell_xf_index(r, c)]
        fmt = book.format_map.get(xf.format_key)
    except (IndexError, KeyError, AttributeError):
        return "General"
    if fmt is None or not fmt.format_str:
        return "General"
    return fmt.format_str
