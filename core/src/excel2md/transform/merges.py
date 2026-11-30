"""Xử lý ô gộp: tra cứu ô gộp trong vùng và điền dữ liệu cho phần thân bảng.

Quy tắc phần dữ liệu:
- Ô gộp dọc: điền giá trị xuống mọi dòng của vùng gộp.
- Ô gộp ngang (kể cả gộp khối nhiều dòng nhiều cột): giữ giá trị ở cột đầu, các cột còn
  lại để trống (None) và ghi vùng gộp vào metadata; gộp khối vẫn được điền xuống ở cột đầu.
"""

from __future__ import annotations

from typing import Any

from excel2md.detect import Region
from excel2md.reader import Cell, MergedRange, Sheet


class MergeMap:
    """Bảng tra (dòng, cột) -> vùng gộp chứa ô đó, chỉ trong phạm vi một Region.

    Vùng gộp chỉ thò một phần vào Region vẫn được ghi nhận (giữ tọa độ gốc).
    """

    def __init__(self, merged_ranges: list[MergedRange], region: Region) -> None:
        self._by_cell: dict[tuple[int, int], MergedRange] = {}
        for rng in merged_ranges:
            r1, c1, r2, c2 = rng
            if r1 == r2 and c1 == c2:
                continue  # "gộp" một ô, không có tác dụng
            top, bottom = max(r1, region.min_row), min(r2, region.max_row)
            left, right = max(c1, region.min_col), min(c2, region.max_col)
            if top > bottom or left > right:
                continue
            for r in range(top, bottom + 1):
                for c in range(left, right + 1):
                    self._by_cell[(r, c)] = rng

    def range_at(self, row: int, col: int) -> MergedRange | None:
        """Vùng gộp chứa ô (row, col), None nếu ô không thuộc vùng gộp nào."""
        return self._by_cell.get((row, col))

    def ranges(self) -> list[MergedRange]:
        """Các vùng gộp giao với Region, không trùng lặp, sắp theo tọa độ."""
        return sorted(set(self._by_cell.values()))

    def cell_at(self, sheet: Sheet, row: int, col: int) -> Cell | None:
        """Ô mang giá trị hiển thị tại (row, col): ô trên-trái nếu thuộc vùng gộp."""
        rng = self.range_at(row, col)
        if rng is not None:
            return sheet.get(rng[0], rng[1])
        return sheet.get(row, col)

    def value_at(self, sheet: Sheet, row: int, col: int) -> Any:
        cell = self.cell_at(sheet, row, col)
        return None if cell is None else cell.value


def is_horizontal(rng: MergedRange) -> bool:
    """Vùng gộp trải từ 2 cột trở lên."""
    return rng[3] > rng[1]


def fill_data_rows(
    sheet: Sheet, region: Region, first_row: int, merges: MergeMap
) -> tuple[list[list[Any]], list[int], list[MergedRange]]:
    """Dựng phần dữ liệu từ dòng first_row đến hết Region.

    Trả về (rows, source_rows, data_merges). Dòng không có ô nào của chính nó (dòng trống,
    hoặc chỉ nằm trong vùng gộp dọc của dòng khác) bị bỏ; source_rows giữ số dòng Excel gốc.
    """
    cols = range(region.min_col, region.max_col + 1)
    rows: list[list[Any]] = []
    source_rows: list[int] = []
    data_merges: set[MergedRange] = set()
    for r in range(first_row, region.max_row + 1):
        if not any((r, c) in sheet.cells for c in cols):
            continue
        values: list[Any] = []
        for c in cols:
            rng = merges.range_at(r, c)
            if rng is not None and is_horizontal(rng):
                data_merges.add(rng)
                # Cột đầu của vùng gộp trong Region (vùng gộp có thể bắt đầu ngoài Region)
                if c != max(rng[1], region.min_col):
                    values.append(None)
                    continue
            values.append(merges.value_at(sheet, r, c))
        rows.append(values)
        source_rows.append(r)
    return rows, source_rows, sorted(data_merges)
