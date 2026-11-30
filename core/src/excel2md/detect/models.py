"""Mô hình dữ liệu đầu ra của bước phát hiện vùng."""

from __future__ import annotations

from dataclasses import dataclass
from enum import StrEnum

from openpyxl.utils import get_column_letter


class RegionKind(StrEnum):
    """Loại vùng: bảng dữ liệu hoặc khối chữ mô tả (quốc hiệu, tiêu đề, chữ ký...)."""

    TABLE = "TABLE"
    DESCRIPTION = "DESCRIPTION"


@dataclass
class Region:
    """Một vùng ô liền nhau trên sheet; tọa độ bắt đầu từ 1 giống Excel."""

    kind: RegionKind
    sheet_name: str
    min_row: int
    min_col: int
    max_row: int
    max_col: int
    # Nội dung chữ của vùng mô tả (None với bảng)
    text: str | None = None

    @property
    def ref(self) -> str:
        """Địa chỉ kiểu A1, ví dụ 'C5:F10' (một ô thì 'A22')."""
        start = f"{get_column_letter(self.min_col)}{self.min_row}"
        end = f"{get_column_letter(self.max_col)}{self.max_row}"
        return start if start == end else f"{start}:{end}"

    @property
    def n_rows(self) -> int:
        return self.max_row - self.min_row + 1

    @property
    def n_cols(self) -> int:
        return self.max_col - self.min_col + 1
