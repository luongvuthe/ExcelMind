"""Mô hình dữ liệu đầu ra của bước transform: FlatTable (làm phẳng), CleanTable (làm sạch)."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import StrEnum
from typing import Any

from excel2md.detect import Region
from excel2md.reader import MergedRange


@dataclass
class FlatTable:
    """Bảng đã làm phẳng: một dòng tiêu đề duy nhất, ô gộp đã được xử lý.

    Cột thứ j ứng với cột Excel source_cols[j] (region.min_col + j, trừ cột "Nhóm" thêm vào).
    rows[i] ứng với dòng Excel source_rows[i].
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
    # Dòng nhóm ("I. Khối Đào tạo") đã chuyển thành cột "Nhóm" ở đầu bảng (cột 0), không còn
    # trong rows; rỗng nếu bảng không có dòng nhóm
    section_rows: list[int] = field(default_factory=list)

    @property
    def first_data_row(self) -> int:
        """Dòng Excel đầu tiên của phần dữ liệu (kể cả khi phần dữ liệu rỗng)."""
        return self.region.min_row + self.title_rows + self.header_rows

    @property
    def source_cols(self) -> list[int]:
        """Số cột Excel gốc của từng cột; cột "Nhóm" thêm vào (không có ô gốc) là 0."""
        cols = list(range(self.region.min_col, self.region.max_col + 1))
        return [0, *cols] if self.section_rows else cols


class ColumnKind(StrEnum):
    """Kiểu cột suy ra ở bước làm sạch."""

    INTEGER = "integer"
    NUMBER = "number"
    PERCENT = "percent"
    CURRENCY = "currency"
    DATE = "date"
    TEXT = "text"
    BOOLEAN = "boolean"
    MIXED = "mixed"

    @property
    def is_numeric(self) -> bool:
        return self in NUMERIC_KINDS


NUMERIC_KINDS = frozenset(
    {ColumnKind.INTEGER, ColumnKind.NUMBER, ColumnKind.PERCENT, ColumnKind.CURRENCY}
)


@dataclass
class ColumnStats:
    """Thống kê nhanh của một cột số (không tính dòng tổng).

    Cột phần trăm tính trên giá trị thập phân (12% -> 0.12).
    """

    count: int  # số ô có giá trị số
    missing: int  # số ô trống / không phải số (kể cả công thức thiếu cache, ô lỗi)
    min: float | None = None
    max: float | None = None
    mean: float | None = None
    sum: float | None = None


@dataclass
class ColumnInfo:
    """Thông tin một cột sau khi làm sạch."""

    name: str
    kind: ColumnKind
    # Cột Excel gốc (1 = A)
    source_col: int
    # Đơn vị tiền tệ (mã ISO, ví dụ "VND") nếu cột là tiền
    currency: str | None = None
    # number_format phổ biến nhất của cột (None nếu không có thông tin sheet)
    number_format: str | None = None
    # Công thức mẫu nếu cột là cột tính toán, số dòng hiện tại thay bằng {r}: "=C{r}+D{r}"
    formula: str | None = None
    # Số ô trống (không tính dòng tổng)
    empty: int = 0
    # Trong số ô trống: số ô có công thức nhưng thiếu giá trị cache (file chưa lưu bằng Excel)
    uncached: int = 0
    # Số ô chứa lỗi Excel ("#DIV/0!", "#REF!"...), giữ nguyên chuỗi trong rows
    errors: int = 0
    stats: ColumnStats | None = None

    @property
    def is_computed(self) -> bool:
        return self.formula is not None


@dataclass
class CleanTable:
    """Bảng đã làm sạch: giá trị chuẩn hóa, kiểu cột, dòng tổng, thống kê.

    rows[i][j] là giá trị đã chuẩn hóa của dòng Excel source_rows[i], cột columns[j]:
    số là int/float (phần trăm đã chia 100), ngày là chuỗi ISO "yyyy-mm-dd",
    logic là bool, ô trống là None, còn lại là chuỗi đã cắt khoảng trắng.
    """

    flat: FlatTable
    columns: list[ColumnInfo]
    rows: list[list[Any]]
    source_rows: list[int]
    # Chỉ số (trong rows) của các dòng tổng
    total_indices: list[int] = field(default_factory=list)

    @property
    def sheet_name(self) -> str:
        return self.flat.sheet_name

    @property
    def region(self) -> Region:
        return self.flat.region

    @property
    def title(self) -> str | None:
        return self.flat.title

    @property
    def column_names(self) -> list[str]:
        return [c.name for c in self.columns]

    @property
    def total_source_rows(self) -> list[int]:
        """Số dòng Excel của các dòng tổng."""
        return [self.source_rows[i] for i in self.total_indices]

    def is_total(self, index: int) -> bool:
        return index in self.total_indices
