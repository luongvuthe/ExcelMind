"""Mô hình dữ liệu của bước xuất: tùy chọn chuyển đổi và Document (đầu ra của pipeline)."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path

from excel2md.detect import DEFAULT_MIN_BLANK_ROWS, Region
from excel2md.transform import CleanTable

# Bảng có nhiều hơn số dòng này thì xuất dạng rút gọn
DEFAULT_MAX_ROWS = 200
# Bảng rút gọn: số dòng đầu và dòng cuối được giữ lại
HEAD_ROWS = 20
TAIL_ROWS = 5


@dataclass
class ConvertOptions:
    """Tùy chọn chuyển đổi Excel -> Markdown."""

    max_rows: int = DEFAULT_MAX_ROWS
    # In công thức cạnh giá trị của ô công thức trong bảng dữ liệu
    include_formulas: bool = False
    # Xuất cả sheet ẩn (mặc định bỏ qua và ghi cảnh báo)
    include_hidden: bool = False
    min_blank_rows: int = DEFAULT_MIN_BLANK_ROWS


@dataclass
class SheetDoc:
    """Một sheet đã xử lý: vùng mô tả và các bảng đã làm sạch."""

    name: str
    hidden: bool
    descriptions: list[Region] = field(default_factory=list)
    tables: list[CleanTable] = field(default_factory=list)
    # Công thức của từng ô (dòng, cột) -> "=...", chỉ có khi include_formulas
    formulas: dict[tuple[int, int], str] = field(default_factory=dict)

    @property
    def is_empty(self) -> bool:
        return not self.descriptions and not self.tables


@dataclass
class Document:
    """Kết quả của pipeline cho một file, sẵn sàng xuất Markdown."""

    source: Path
    sheets: list[SheetDoc] = field(default_factory=list)
    # Cảnh báo cho người dùng (tiếng Việt): của reader và của pipeline
    warnings: list[str] = field(default_factory=list)
    # Thời điểm chuyển đổi (trường updated của front matter)
    updated: dt.datetime = field(
        default_factory=lambda: dt.datetime.now().astimezone().replace(microsecond=0)
    )

    @property
    def n_tables(self) -> int:
        return sum(len(s.tables) for s in self.sheets)
