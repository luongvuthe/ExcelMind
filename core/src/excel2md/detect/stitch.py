"""Nối các mảnh của một bảng bị tách rời vì cột trống hoặc dòng trống chen giữa.

ndimage.label coi 1 cột trống / 1 dòng trống là ranh giới, nên bảng có cột để trống
("cột dự phòng") hoặc dòng trống xen giữa dữ liệu bị cắt thành nhiều vùng. Sau khi phân loại,
bước này gộp lại:
- Nối ngang: hai vùng cùng dòng bắt đầu, cách nhau <= MAX_GAP_COLS cột trống, có dữ liệu trên
  gần như cùng các dòng (>= MIN_SHARED_ROWS), không vùng nào
  có tên bảng (một ô duy nhất) ở dòng đầu, và không có vùng phía trên (tên/tiêu đề bảng) chỉ
  phủ một trong hai mảnh (hai bảng multi_table đặt cạnh nhau).
- Nối dọc: vùng dưới cùng cột với vùng TABLE phía trên, cách <= MAX_GAP_ROWS dòng trống, và dòng
  đầu của vùng dưới "giống dữ liệu" của vùng trên (kiểu từng cột khớp >= PROFILE_MATCH); vùng
  trên chỉ có dòng tiêu đề thì nối khi dòng đầu vùng dưới có số/ngày.
Mọi ngưỡng ở đầu module.
"""

from __future__ import annotations

import re
import unicodedata
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass

from excel2md.reader import Cell, Sheet

from .classify import classify_region
from .models import RegionKind

# Số cột trống tối đa giữa hai mảnh nằm ngang của cùng một bảng
MAX_GAP_COLS = 1
# Số dòng trống tối đa giữa hai mảnh nằm dọc của cùng một bảng
MAX_GAP_ROWS = 2
# Nối ngang: tỉ lệ dòng dữ liệu chung tối thiểu (so với mảnh có nhiều dòng dữ liệu hơn)
MIN_SHARED_ROWS = 0.8
# Số dòng cuối của vùng trên dùng làm mẫu kiểu cột khi nối dọc
PROFILE_ROWS = 5
# Tỉ lệ ô (khác trống) ở dòng đầu vùng dưới phải khớp kiểu cột của vùng trên
PROFILE_MATCH = 0.8
# Dòng đầu vùng dưới phải có ít nhất bấy nhiêu ô để so kiểu (1 ô: tên bảng/ghi chú)
PROFILE_MIN_CELLS = 2

# Chuỗi trông như số: 1.500.000 | 1,234.5 | -12,5% | 12.500 đ | 100 VND
_NUMBER_RE = re.compile(
    r"^[-+(]?\s*[$€]?\s*\d[\d.,\s]*\)?\s*(%|đ|đồng|vnd|vnđ|usd)?$", re.IGNORECASE
)
# Chuỗi trông như ngày: 29/11/2026, 2026-11-29, 29-11-26
_DATE_RE = re.compile(r"^(\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}|\d{4}-\d{1,2}-\d{1,2})$")

Box = tuple[int, int, int, int]


@dataclass
class Piece:
    """Một vùng đang xét nối: bounding box và loại (TABLE/DESCRIPTION)."""

    box: Box
    kind: RegionKind

    @property
    def min_row(self) -> int:
        return self.box[0]

    @property
    def min_col(self) -> int:
        return self.box[1]

    @property
    def max_row(self) -> int:
        return self.box[2]

    @property
    def max_col(self) -> int:
        return self.box[3]

    def covers_cols(self, other: Piece) -> bool:
        return self.min_col <= other.min_col and other.max_col <= self.max_col


def cell_kind(cell: Cell | None) -> str:
    """Kiểu thô của ô để so cấu trúc: empty | num | date | bool | text.

    Ô chuỗi (CSV) được nhận số/ngày theo hình dạng; ô công thức thiếu cache coi là số.
    """
    if cell is None:
        return "empty"
    if cell.data_type in ("number", "error", "unknown"):
        return "num"
    if cell.data_type in ("date", "bool"):
        return cell.data_type
    text = unicodedata.normalize("NFC", str(cell.value)).strip()
    if not text:
        return "empty"
    if _DATE_RE.match(text):
        return "date"
    if _NUMBER_RE.match(text):
        return "num"
    return "text"


def row_kinds(sheet: Sheet, row: int, min_col: int, max_col: int) -> list[str]:
    return [cell_kind(sheet.get(row, c)) for c in range(min_col, max_col + 1)]


def _rows_with_cells(sheet: Sheet, box: Box) -> list[int]:
    rows = {
        r for (r, c) in sheet.cells if box[0] <= r <= box[2] and box[1] <= c <= box[3]
    }
    return sorted(rows)


def _filled_rows(sheet: Sheet, piece: Piece) -> set[int]:
    """Dòng "dữ liệu" của mảnh: có >= 2 ô (mảnh 1 cột: >= 1 ô), tính cả ô nằm trong vùng gộp
    có dữ liệu. Dòng ghi chú 1 ô bị bỏ qua."""
    need = min(2, piece.max_col - piece.min_col + 1)
    occupied = {
        (r, c)
        for (r, c) in sheet.cells
        if piece.min_row <= r <= piece.max_row and piece.min_col <= c <= piece.max_col
    }
    for r1, c1, r2, c2 in sheet.merged_ranges:
        if (r1, c1) not in sheet.cells:
            continue
        for r in range(max(r1, piece.min_row), min(r2, piece.max_row) + 1):
            for c in range(max(c1, piece.min_col), min(c2, piece.max_col) + 1):
                occupied.add((r, c))
    counts = Counter(r for r, _ in occupied)
    return {r for r, n in counts.items() if n >= need}


def _has_title_row(sheet: Sheet, piece: Piece) -> bool:
    """Dòng đầu chỉ có một ô trong khi vùng rộng >= 2 cột: tên bảng hoặc ghi chú."""
    if piece.max_col == piece.min_col:
        return False
    kinds = row_kinds(sheet, piece.min_row, piece.min_col, piece.max_col)
    return sum(k != "empty" for k in kinds) == 1


def _split_by_piece_above(pieces: list[Piece], a: Piece, b: Piece) -> bool:
    """Có vùng ngay phía trên (cách <= MAX_GAP_ROWS dòng) phủ cột của đúng một trong hai mảnh:
    a và b thuộc hai bảng khác nhau (mỗi bảng có tên/tiêu đề riêng)."""
    top = min(a.min_row, b.min_row)
    for p in pieces:
        if p is a or p is b or not 0 <= top - p.max_row - 1 <= MAX_GAP_ROWS:
            continue
        if p.covers_cols(a) != p.covers_cols(b):
            return True
    return False


def _can_join_horizontal(
    sheet: Sheet, pieces: list[Piece], left: Piece, right: Piece
) -> bool:
    gap = right.min_col - left.max_col - 1
    if not 1 <= gap <= MAX_GAP_COLS or left.min_row != right.min_row:
        return False
    if _has_title_row(sheet, left) or _has_title_row(sheet, right):
        return False
    # Hai nửa của một bảng có dữ liệu trên cùng các dòng; ô ghi chú lẻ bên cạnh thì không
    a, b = _filled_rows(sheet, left), _filled_rows(sheet, right)
    if len(a & b) < MIN_SHARED_ROWS * max(len(a), len(b)):
        return False
    return not _split_by_piece_above(pieces, left, right)


def _column_profile(sheet: Sheet, upper: Piece) -> list[str] | None:
    """Kiểu phổ biến của từng cột trên PROFILE_ROWS dòng dữ liệu cuối của vùng trên.

    Dòng dữ liệu = dòng có ít nhất một ô số/ngày/bool. None nếu vùng trên không có dòng nào như
    vậy (chỉ có tiêu đề).
    """
    rows = [
        r
        for r in _rows_with_cells(sheet, upper.box)
        if any(
            k in ("num", "date", "bool")
            for k in row_kinds(sheet, r, upper.min_col, upper.max_col)
        )
    ][-PROFILE_ROWS:]
    if not rows:
        return None
    profile = []
    for c in range(upper.min_col, upper.max_col + 1):
        kinds = [cell_kind(sheet.get(r, c)) for r in rows]
        kinds = [k for k in kinds if k != "empty"]
        profile.append(Counter(kinds).most_common(1)[0][0] if kinds else "empty")
    return profile


def _can_join_vertical(
    sheet: Sheet, pieces: list[Piece], upper: Piece, lower: Piece
) -> bool:
    gap = lower.min_row - upper.max_row - 1
    if upper.kind is not RegionKind.TABLE or not 1 <= gap <= MAX_GAP_ROWS:
        return False
    if (lower.min_col, lower.max_col) != (upper.min_col, upper.max_col):
        return False
    first = row_kinds(sheet, lower.min_row, lower.min_col, lower.max_col)
    filled = [(k, j) for j, k in enumerate(first) if k != "empty"]
    if len(filled) < PROFILE_MIN_CELLS:
        return False
    profile = _column_profile(sheet, upper)
    if profile is None:  # vùng trên chỉ có tiêu đề: vùng dưới phải bắt đầu bằng dữ liệu
        return any(k in ("num", "date") for k, _ in filled)
    matched = sum(1 for k, j in filled if profile[j] in (k, "empty"))
    return matched >= PROFILE_MATCH * len(filled)


def _union(a: Piece, b: Piece) -> Box:
    return (
        min(a.min_row, b.min_row),
        min(a.min_col, b.min_col),
        max(a.max_row, b.max_row),
        max(a.max_col, b.max_col),
    )


def _merged_kind(sheet: Sheet, a: Piece, b: Piece, box: Box) -> RegionKind:
    if RegionKind.TABLE in (a.kind, b.kind):
        return RegionKind.TABLE
    return classify_region(sheet, *box)


Joinable = Callable[[Sheet, list[Piece], Piece, Piece], bool]


def _join_all(sheet: Sheet, pieces: list[Piece], joinable: Joinable) -> list[Piece]:
    result = sorted(pieces, key=lambda p: (p.min_row, p.min_col))
    changed = True
    while changed:
        changed = False
        for a in result:
            for b in result:
                if a is b or not joinable(sheet, result, a, b):
                    continue
                box = _union(a, b)
                merged = Piece(box, _merged_kind(sheet, a, b, box))
                result = [p for p in result if p is not a and p is not b]
                result.append(merged)
                result.sort(key=lambda p: (p.min_row, p.min_col))
                changed = True
                break
            if changed:
                break
    return result


def stitch_pieces(sheet: Sheet, pieces: list[Piece]) -> list[Piece]:
    """Nối lặp các mảnh: ngang trước (theo từng dải dòng), rồi dọc."""
    return _join_all(
        sheet, _join_all(sheet, pieces, _can_join_horizontal), _can_join_vertical
    )
