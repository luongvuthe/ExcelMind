"""Phân loại vùng thành TABLE hoặc DESCRIPTION bằng heuristic.

Mọi ngưỡng và từ khóa nằm ở đầu file để dễ chỉnh.
"""

from __future__ import annotations

import unicodedata
from collections import Counter
from datetime import date, datetime

from excel2md.reader import Cell, Sheet

from .models import RegionKind

# Ô gộp ngang có từ bấy nhiêu cột trở lên được coi là "gộp rộng" (tiêu đề, quốc hiệu)
WIDE_MERGE_MIN_COLS = 3
# Từ khóa của biểu mẫu hành chính (so sánh không phân biệt hoa thường, đã chuẩn hóa NFC)
DESCRIPTION_KEYWORDS = (
    "cộng hòa",
    "cộng hoà",
    "độc lập",
    "người lập",
    "ký tên",
    "(ký",
    "kính gửi",
    "nơi nhận",
)
# Luật từ khóa chỉ áp dụng cho vùng có tối đa bấy nhiêu dòng, để bảng lớn có ô chứa
# "Người lập" không bị nhận nhầm là mô tả
KEYWORD_MAX_ROWS = 6
# Một cột được coi là "lặp" khi tỉ lệ kiểu dữ liệu phổ biến nhất (bỏ dòng đầu) đạt ngưỡng
COLUMN_TYPE_CONSISTENCY = 0.6
# Số giá trị tối thiểu bên dưới dòng đầu để xét một cột có lặp hay không
MIN_VALUES_PER_COLUMN = 2
# Vùng toàn chữ, không lặp theo cột và mật độ ô dưới ngưỡng này thì coi là mô tả
SPARSE_TEXT_DENSITY = 0.5


def region_cells(
    sheet: Sheet, min_row: int, min_col: int, max_row: int, max_col: int
) -> list[Cell]:
    """Các ô có dữ liệu trong vùng, theo thứ tự đọc (dòng rồi cột)."""
    cells = [
        cell
        for (r, c), cell in sheet.cells.items()
        if min_row <= r <= max_row and min_col <= c <= max_col
    ]
    cells.sort(key=lambda x: (x.row, x.col))
    return cells


def _normalize(text: str) -> str:
    return unicodedata.normalize("NFC", text).casefold()


def has_keyword(cells: list[Cell]) -> bool:
    """Có ô chữ nào chứa từ khóa biểu mẫu hành chính không."""
    for cell in cells:
        if isinstance(cell.value, str):
            text = _normalize(cell.value)
            if any(k in text for k in DESCRIPTION_KEYWORDS):
                return True
    return False


def _all_wide_merges(sheet: Sheet, cells: list[Cell]) -> bool:
    """Mọi ô đều là ô trên-trái của một vùng gộp ngang rộng."""
    wide = {
        (r1, c1)
        for r1, c1, _, c2 in sheet.merged_ranges
        if c2 - c1 + 1 >= WIDE_MERGE_MIN_COLS
    }
    return bool(cells) and all((c.row, c.col) in wide for c in cells)


def _repeats_by_column(cells: list[Cell]) -> bool:
    """Dữ liệu lặp theo cột: phần lớn cột có kiểu dữ liệu nhất quán (bỏ dòng đầu)."""
    first_row = min(c.row for c in cells)
    by_col: dict[int, list[str]] = {}
    for c in cells:
        if c.row > first_row:
            by_col.setdefault(c.col, []).append(c.data_type)
    # Chỉ xét cột có từ 2 giá trị bên dưới dòng đầu (1 giá trị thì chưa gọi là lặp)
    scores = [
        Counter(types).most_common(1)[0][1] / len(types)
        for types in by_col.values()
        if len(types) >= MIN_VALUES_PER_COLUMN
    ]
    if len(scores) < 2:
        return False
    consistent = sum(1 for s in scores if s >= COLUMN_TYPE_CONSISTENCY)
    return consistent / len(scores) >= 0.5


def classify_region(
    sheet: Sheet, min_row: int, min_col: int, max_row: int, max_col: int
) -> RegionKind:
    """Quyết định vùng là TABLE hay DESCRIPTION (các luật xét theo thứ tự)."""
    cells = region_cells(sheet, min_row, min_col, max_row, max_col)
    if not cells:
        return RegionKind.DESCRIPTION
    rows = {c.row for c in cells}
    cols = {c.col for c in cells}
    text_only = all(c.data_type == "string" for c in cells)

    # 1. Chỉ một dòng hoặc một cột, toàn chữ: tiêu đề, ghi chú, khối chữ ký
    if text_only and (len(rows) == 1 or len(cols) == 1):
        return RegionKind.DESCRIPTION
    # 2. Toàn ô gộp ngang rộng: quốc hiệu, tên cơ quan, tiêu đề báo cáo
    if _all_wide_merges(sheet, cells):
        return RegionKind.DESCRIPTION
    # 3. Từ khóa biểu mẫu hành chính trong vùng nhỏ
    if len(rows) <= KEYWORD_MAX_ROWS and has_keyword(cells):
        return RegionKind.DESCRIPTION
    # 4. Từ 2 dòng, 2 cột trở lên với dữ liệu lặp theo cột
    if len(rows) >= 2 and len(cols) >= 2 and _repeats_by_column(cells):
        return RegionKind.TABLE
    # 5. Khối chữ thưa thớt, không có cấu trúc cột
    density = len(cells) / (len(rows) * len(cols))
    if text_only and density < SPARSE_TEXT_DENSITY:
        return RegionKind.DESCRIPTION
    # Trường hợp mơ hồ: coi là bảng để không mất dữ liệu có cấu trúc
    return RegionKind.TABLE


def _format_value(cell: Cell) -> str:
    value = cell.value
    if value is None:
        return f"={cell.formula}" if cell.formula else ""
    if isinstance(value, datetime) and value.time() != datetime.min.time():
        return value.strftime("%d/%m/%Y %H:%M")
    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")
    return str(value).strip()


def region_text(
    sheet: Sheet, min_row: int, min_col: int, max_row: int, max_col: int
) -> str:
    """Ghép chữ trong vùng: cùng dòng nối bằng ' | ', khác dòng xuống dòng."""
    lines: dict[int, list[str]] = {}
    for cell in region_cells(sheet, min_row, min_col, max_row, max_col):
        text = _format_value(cell)
        if text:
            lines.setdefault(cell.row, []).append(text)
    return "\n".join(" | ".join(parts) for _, parts in sorted(lines.items()))
