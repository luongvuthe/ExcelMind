"""Mô hình dữ liệu đầu ra của bước làm phẳng bảng."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from excel2md.detect import Region
from excel2md.reader import MergedRange


@dataclass
class FlatTable:
    """Bảng đã làm phẳng: một dòng tiêu đề duy nhất, ô gộp đã được xử lý.

    Cột thứ j ứng với cột Excel region.min_col + j. rows[i] ứng với dòng Excel source_rows[i].
    """

    sheet_name: str
    region: Region
    # Tên cột đã làm phẳng, không trùng nhau
    columns: list[str]
    # Giá trị thô (chưa chuẩn hóa); None là ô trống hoặc công thức thiếu giá trị cache
    rows: list[list[Any]]
    # Số tầng tiêu đề (không tính dòng tên bảng)
    header_rows: int
    # Số dòng Excel gốc của từng dòng trong rows, để dẫn nguồn
    source_rows: list[int]
    # Tên bảng nằm sát trên bảng (bị P2 gộp chung vào vùng), nhiều dòng nối bằng "\n"
    title: str | None = None
    # Số dòng tên bảng ở đầu vùng đã tách ra
    title_rows: int = 0
    # Ô gộp ngang trong phần dữ liệu (chỉ giữ giá trị ở cột đầu), dạng
    # (min_row, min_col, max_row, max_col) theo tọa độ Excel
    data_merges: list[MergedRange] = field(default_factory=list)

    @property
    def first_data_row(self) -> int:
        """Dòng Excel đầu tiên của phần dữ liệu (kể cả khi phần dữ liệu rỗng)."""
        return self.region.min_row + self.title_rows + self.header_rows

    @property
    def source_cols(self) -> list[int]:
        """Số cột Excel gốc của từng cột."""
        return list(range(self.region.min_col, self.region.max_col + 1))
