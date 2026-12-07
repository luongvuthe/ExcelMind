"""Xác định tên bảng, số tầng tiêu đề và làm phẳng tiêu đề nhiều tầng.

Mọi ngưỡng nằm ở đầu file để dễ chỉnh.
"""

from __future__ import annotations

import re
from collections import Counter
from datetime import date, datetime
from typing import Any

from openpyxl.utils import get_column_letter

from excel2md.detect import Region
from excel2md.reader import Sheet

from .merges import MergeMap, is_horizontal

# Số tầng tiêu đề tối đa
MAX_HEADER_ROWS = 4
# Dòng nhóm trong dữ liệu ("I. Khối Đào tạo", "A) Miền Bắc"): cần ít nhất từng này dòng
MIN_SECTIONS = 2
SECTION_PATTERN = re.compile(r"^\s*([IVXLC]+|[A-Z])\s*[.)]\s+\S")
# Tên cột chứa tên nhóm (thêm vào đầu bảng)
SECTION_COLUMN = "Nhóm"
# Số dòng tên bảng tối đa ở đầu vùng (tên bảng + một dòng phụ đề)
MAX_TITLE_ROWS = 2
# Ô gộp ngang phủ từ tỉ lệ này của chiều rộng vùng trở lên thì là tên bảng
TITLE_MIN_SPAN_RATIO = 0.8
# Ô chữ đơn lẻ (không gộp) chỉ được coi là tên bảng khi vùng rộng từ bấy nhiêu cột
TITLE_MIN_COLS = 3
# Dòng "chủ yếu là chữ" khi tỉ lệ ô chữ trong các ô có dữ liệu đạt ngưỡng này
HEADER_TEXT_RATIO = 0.6
# Dòng "khớp kiểu với các dòng bên dưới" khi tỉ lệ cột khớp kiểu phổ biến đạt ngưỡng này
DATA_MATCH_RATIO = 0.8
# Số dòng bên dưới dùng để tìm kiểu phổ biến của mỗi cột
TYPE_SAMPLE_ROWS = 20
# Chuỗi nối các tầng tiêu đề
HEADER_SEPARATOR = " - "
# Tiền tố tên cột không có tiêu đề, theo sau là chữ cái cột Excel
UNNAMED_PREFIX = "Cột_"


def format_label(value: Any) -> str:
    """Đổi giá trị ô tiêu đề thành chuỗi; gom khoảng trắng và xuống dòng thành 1 dấu cách."""
    if value is None:
        return ""
    if isinstance(value, datetime):
        if value.time() != datetime.min.time():
            return value.strftime("%d/%m/%Y %H:%M")
        return value.strftime("%d/%m/%Y")
    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return " ".join(str(value).split())


def _row_origins(
    sheet: Sheet, region: Region, row: int, merges: MergeMap
) -> dict[tuple[int, int], Any]:
    """Các ô có dữ liệu hiển thị trên dòng (ô gộp tính một lần), khóa là tọa độ ô gốc."""
    out: dict[tuple[int, int], Any] = {}
    for c in range(region.min_col, region.max_col + 1):
        cell = merges.cell_at(sheet, row, c)
        if cell is not None:
            out[(cell.row, cell.col)] = cell
    return out


def _title_text(sheet: Sheet, region: Region, row: int, merges: MergeMap) -> str | None:
    """Chữ của dòng tên bảng, None nếu dòng không phải tên bảng.

    Tên bảng: dòng chỉ có đúng một ô chữ, ô đó thuộc chính dòng này và gộp ngang phủ gần
    hết chiều rộng vùng, hoặc không gộp nhưng vùng đủ rộng (chữ gõ ở ô đầu rồi tràn sang).
    """
    origins = _row_origins(sheet, region, row, merges)
    if len(origins) != 1:
        return None
    cell = next(iter(origins.values()))
    text = format_label(cell.value) if isinstance(cell.value, str) else ""
    if not text or cell.row != row:
        return None
    width = region.n_cols
    rng = merges.range_at(cell.row, cell.col)
    if rng is None:
        return text if width >= TITLE_MIN_COLS else None
    if rng[0] != rng[2] or width < 2:
        return None  # gộp dọc: là tiêu đề cột, không phải tên bảng
    span = min(rng[3], region.max_col) - max(rng[1], region.min_col) + 1
    return text if span / width >= TITLE_MIN_SPAN_RATIO else None


def section_text(
    sheet: Sheet, region: Region, row: int, merges: MergeMap
) -> str | None:
    """Chữ của dòng nhóm ("I. Khối Đào tạo"), None nếu không phải.

    Dòng nhóm: một ô chữ duy nhất của chính dòng này, gộp ngang phủ >= TITLE_MIN_SPAN_RATIO
    chiều rộng; hoặc không gộp nhưng có dạng đánh số mục SECTION_PATTERN. Dòng chỉ có tên mà
    thiếu số liệu (không gộp, không đánh số) KHÔNG phải dòng nhóm.
    """
    text = _title_text(sheet, region, row, merges)
    if text is None:
        return None
    cell = next(iter(_row_origins(sheet, region, row, merges).values()))
    if merges.range_at(cell.row, cell.col) is not None or SECTION_PATTERN.match(text):
        return text
    return None


def find_section_rows(
    sheet: Sheet, region: Region, first_row: int, merges: MergeMap
) -> dict[int, str]:
    """Các dòng nhóm từ first_row đến hết vùng; chỉ tính khi có >= MIN_SECTIONS dòng (một
    dòng gộp đơn lẻ có thể là ghi chú hay tên phụ, không phải cấu trúc nhóm)."""
    found = {
        r: text
        for r in range(first_row, region.max_row + 1)
        if (text := section_text(sheet, region, r, merges)) is not None
    }
    return found if len(found) >= MIN_SECTIONS else {}


def detect_title(
    sheet: Sheet, region: Region, merges: MergeMap
) -> tuple[int, str | None]:
    """Tách các dòng tên bảng ở đầu vùng. Trả về (số dòng, chữ nối bằng xuống dòng).

    Luôn chừa lại ít nhất 2 dòng (tiêu đề cột + dữ liệu).
    """
    texts: list[str] = []
    for row in range(region.min_row, region.min_row + MAX_TITLE_ROWS):
        if region.max_row - row + 1 <= 2:
            break
        text = _title_text(sheet, region, row, merges)
        if text is None:
            break
        texts.append(text)
    return len(texts), ("\n".join(texts) if texts else None)


def _type_at(sheet: Sheet, row: int, col: int, merges: MergeMap) -> str | None:
    cell = merges.cell_at(sheet, row, col)
    return None if cell is None else cell.data_type


def _looks_like_header(
    sheet: Sheet, region: Region, row: int, merges: MergeMap
) -> bool:
    """Dòng chủ yếu là chữ, hoặc có ô gộp ngang."""
    for c in range(region.min_col, region.max_col + 1):
        rng = merges.range_at(row, c)
        if rng is not None and is_horizontal(rng):
            return True
    origins = _row_origins(sheet, region, row, merges)
    if not origins:
        return False
    text = sum(1 for cell in origins.values() if cell.data_type == "string")
    return text / len(origins) >= HEADER_TEXT_RATIO


def _matches_below(sheet: Sheet, region: Region, row: int, merges: MergeMap) -> bool:
    """Kiểu dữ liệu của dòng khớp kiểu phổ biến của từng cột ở các dòng bên dưới."""
    last = min(region.max_row, row + TYPE_SAMPLE_ROWS)
    compared = matched = 0
    for c in range(region.min_col, region.max_col + 1):
        own = _type_at(sheet, row, c, merges)
        if own is None:
            continue
        below = [
            t
            for r in range(row + 1, last + 1)
            if (t := _type_at(sheet, r, c, merges)) is not None
        ]
        if not below:
            continue
        compared += 1
        if Counter(below).most_common(1)[0][0] == own:
            matched += 1
    return compared > 0 and matched / compared >= DATA_MATCH_RATIO


def _vertical_end(region: Region, start: int, n: int, merges: MergeMap) -> int:
    """Dòng cuối của các ô gộp dọc bắt đầu trong n tầng tiêu đề đầu tiên."""
    end = start + n - 1
    for r1, _, r2, _ in merges.ranges():
        if start <= r1 <= start + n - 1:
            end = max(end, r2)
    return end


def detect_header_rows(
    sheet: Sheet,
    region: Region,
    start: int,
    merges: MergeMap,
    stop_rows: frozenset[int] | set[int] = frozenset(),
) -> int:
    """Số tầng tiêu đề, bắt đầu từ dòng start (sau tên bảng).

    Dòng đầu luôn là tiêu đề. Dòng tiếp theo là tiêu đề nếu nằm trong ô gộp dọc của tầng
    trên, hoặc (chủ yếu là chữ/có gộp ngang) và kiểu không khớp các dòng bên dưới.
    Dòng trong stop_rows (dòng nhóm) luôn là dữ liệu.
    Tối đa MAX_HEADER_ROWS tầng và luôn chừa ít nhất một dòng dữ liệu.
    """
    available = region.max_row - start + 1
    if available <= 1:
        return max(available, 0)
    limit = min(MAX_HEADER_ROWS, available - 1)
    n = 1
    while n < limit:
        row = start + n
        if row in stop_rows:
            break
        if row <= _vertical_end(region, start, n, merges):
            n += 1
            continue
        if not _looks_like_header(sheet, region, row, merges):
            break
        if _matches_below(sheet, region, row, merges):
            break
        n += 1
    return n


def make_unique(names: list[str]) -> list[str]:
    """Thêm hậu tố _2, _3... cho tên trùng (tên xuất hiện đầu tiên giữ nguyên)."""
    seen: set[str] = set()
    out: list[str] = []
    for name in names:
        candidate, k = name, 1
        while candidate in seen:
            k += 1
            candidate = f"{name}_{k}"
        seen.add(candidate)
        out.append(candidate)
    return out


def flatten_header(
    sheet: Sheet, region: Region, start: int, n_rows: int, merges: MergeMap
) -> list[str]:
    """Tên cột phẳng từ n_rows tầng tiêu đề bắt đầu ở dòng start.

    Ô gộp ngang được lặp cho mọi cột con; các tầng nối bằng HEADER_SEPARATOR; tầng liền
    nhau giống nhau (ô gộp dọc) chỉ giữ một; cột không tên thành "Cột_<chữ cái>".
    """
    names: list[str] = []
    for c in range(region.min_col, region.max_col + 1):
        parts: list[str] = []
        for r in range(start, start + n_rows):
            label = format_label(merges.value_at(sheet, r, c))
            if label and (not parts or parts[-1] != label):
                parts.append(label)
        name = HEADER_SEPARATOR.join(parts)
        names.append(name or f"{UNNAMED_PREFIX}{get_column_letter(c)}")
    return make_unique(names)
