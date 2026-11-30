"""Mô hình dữ liệu đầu ra của bước đọc file.

Chỉ số dòng/cột bắt đầu từ 1 giống Excel.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

from openpyxl.utils import get_column_letter

# Kiểu dữ liệu của ô, suy từ giá trị đọc được (chưa chuẩn hóa, việc đó ở bước transform)
CellType = Literal["string", "number", "bool", "date", "error", "unknown"]

# (min_row, min_col, max_row, max_col)
MergedRange = tuple[int, int, int, int]


@dataclass
class Cell:
    """Một ô có dữ liệu."""

    row: int
    col: int
    value: Any
    formula: str | None = None
    number_format: str = "General"
    data_type: CellType = "string"
    # True khi ô có công thức nhưng file không lưu sẵn kết quả (chưa từng lưu bằng Excel)
    value_missing: bool = False

    @property
    def ref(self) -> str:
        """Địa chỉ kiểu Excel, ví dụ 'B3'."""
        return f"{get_column_letter(self.col)}{self.row}"


@dataclass
class Sheet:
    """Một sheet; chỉ chứa các ô có dữ liệu thật."""

    name: str
    hidden: bool
    n_rows: int  # dòng cuối cùng có dữ liệu (0 nếu sheet trống)
    n_cols: int  # cột cuối cùng có dữ liệu (0 nếu sheet trống)
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    merged_ranges: list[MergedRange] = field(default_factory=list)

    def get(self, row: int, col: int) -> Cell | None:
        """Lấy ô theo (dòng, cột), None nếu ô trống."""
        return self.cells.get((row, col))

    @property
    def min_row(self) -> int:
        return min((r for r, _ in self.cells), default=0)

    @property
    def min_col(self) -> int:
        return min((c for _, c in self.cells), default=0)

    @property
    def used_range(self) -> str:
        """Vùng có dữ liệu kiểu Excel, ví dụ 'C5:F10'; chuỗi rỗng nếu sheet trống."""
        if not self.cells:
            return ""
        top_left = f"{get_column_letter(self.min_col)}{self.min_row}"
        return f"{top_left}:{get_column_letter(self.n_cols)}{self.n_rows}"


@dataclass
class Workbook:
    """Toàn bộ file đã đọc."""

    path: Path
    sheets: list[Sheet] = field(default_factory=list)
    # Cảnh báo cho người dùng (tiếng Việt), sẽ được đưa vào front matter Markdown
    warnings: list[str] = field(default_factory=list)

    def sheet(self, name: str) -> Sheet:
        """Lấy sheet theo tên, KeyError nếu không có."""
        for s in self.sheets:
            if s.name == name:
                return s
        raise KeyError(name)


def has_content(value: Any) -> bool:
    """Ô được coi là có dữ liệu nếu giá trị khác None và không phải chuỗi toàn khoảng trắng."""
    if value is None:
        return False
    return not (isinstance(value, str) and not value.strip())


def compute_bounds(
    cells: dict[tuple[int, int], Cell], merged: list[MergedRange]
) -> tuple[int, int]:
    """Tính (n_rows, n_cols) từ các ô có dữ liệu.

    Vùng gộp có ô trên-trái chứa dữ liệu cũng được tính, vì ô gộp trải ra tới max_col/max_row.
    """
    n_rows = max((r for r, _ in cells), default=0)
    n_cols = max((c for _, c in cells), default=0)
    for min_r, min_c, max_r, max_c in merged:
        if (min_r, min_c) in cells:
            n_rows = max(n_rows, max_r)
            n_cols = max(n_cols, max_c)
    return n_rows, n_cols
