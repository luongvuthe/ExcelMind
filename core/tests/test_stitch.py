"""Test nối mảnh bảng bị cột trống / dòng trống cắt rời (detect/stitch.py)."""

from __future__ import annotations

from typing import Any

from test_detect import make_sheet

from excel2md.detect import RegionKind, detect_regions
from excel2md.detect.stitch import cell_kind
from excel2md.reader import Cell


def regions(
    values: dict[str, Any], merged: list | None = None
) -> list[tuple[str, str]]:
    return [(r.kind.value, r.ref) for r in detect_regions(make_sheet(values, merged))]


def table_with_gaps(
    rows: list[int], blank_col: bool = True, header_row: int = 1
) -> dict[str, Any]:
    """Bảng Mã | Tên | (C trống) | Phòng | Lương; dữ liệu ở các dòng `rows`."""
    cols = ["A", "B", "D", "E"] if blank_col else ["A", "B", "C", "D"]
    v: dict[str, Any] = dict(
        zip(
            (f"{c}{header_row}" for c in cols),
            ["Mã NV", "Họ và tên", "Phòng", "Lương"],
            strict=True,
        )
    )
    for k, r in enumerate(rows):
        v |= {
            f"{cols[0]}{r}": f"NV{k:03d}",
            f"{cols[1]}{r}": f"Người {k}",
            f"{cols[2]}{r}": "Kế toán" if k % 2 else "Kỹ thuật",
            f"{cols[3]}{r}": 10_000_000 + k,
        }
    return v


def test_cell_kind_shapes() -> None:
    def s(v: str) -> Cell:
        return Cell(1, 1, v, data_type="string")

    assert cell_kind(s("1.500.000")) == "num"
    assert cell_kind(s("12,5%")) == "num"
    assert cell_kind(s("29/11/2026")) == "date"
    assert cell_kind(s("Kế toán")) == "text"
    assert cell_kind(None) == "empty"
    assert cell_kind(Cell(1, 1, None, formula="=A1", data_type="unknown")) == "num"


def test_blank_column_inside_table_joined() -> None:
    assert regions(table_with_gaps([2, 3, 4])) == [("TABLE", "A1:E4")]


def test_blank_rows_inside_table_joined() -> None:
    # Dòng trống sau dòng 3 và dòng 6, kèm cột trống C
    got = regions(table_with_gaps([2, 3, 5, 6, 8, 9]))
    assert got == [("TABLE", "A1:E9")]


def test_single_row_fragment_joined() -> None:
    # Mảnh chỉ một dòng (trước đây có thể bị coi là mô tả) vẫn được nối
    assert regions(table_with_gaps([2, 3, 5])) == [("TABLE", "A1:E5")]


def test_csv_like_string_cells_joined() -> None:
    v = {k: str(x) for k, x in table_with_gaps([2, 3, 5, 6]).items()}
    assert regions(v) == [("TABLE", "A1:E6")]


def test_note_below_table_not_joined() -> None:
    v = table_with_gaps([2, 3, 4], blank_col=False)
    v["A6"] = "Ghi chú: số liệu tạm tính"
    assert regions(v) == [("TABLE", "A1:D4"), ("DESCRIPTION", "A6")]


def test_side_note_not_joined() -> None:
    v = table_with_gaps([2, 3, 4, 5], blank_col=False)
    v["F1"] = "Ghi chú:"
    v["F3"] = "(*) Số liệu tạm tính"
    kinds = regions(v)
    assert ("TABLE", "A1:D5") in kinds and len(kinds) == 3


def test_second_table_below_with_own_header_not_joined() -> None:
    # Bảng 2 bắt đầu bằng dòng tiêu đề (chữ ở cột số) cách 1 dòng trống: không nối
    v = table_with_gaps([2, 3], blank_col=False) | table_with_gaps(
        [6, 7], blank_col=False, header_row=5
    )
    assert regions(v) == [("TABLE", "A1:D3"), ("TABLE", "A5:D7")]


def test_second_table_below_with_title_not_joined() -> None:
    v = table_with_gaps([2, 3], blank_col=False)
    v["A5"] = "BẢNG 2: PHÒNG KINH DOANH"
    v |= table_with_gaps([7, 8], blank_col=False, header_row=6)
    assert [r for r in regions(v, [(5, 1, 5, 4)]) if r[0] == "TABLE"] == [
        ("TABLE", "A1:D3"),
        ("TABLE", "A5:D8"),
    ]


def test_side_by_side_tables_with_titles_not_joined() -> None:
    """Hai bảng đặt cạnh nhau (cách 1 cột), mỗi bảng có tên gộp ngang và cột trống bên trong:
    mỗi bảng được nối lại riêng, không nối sang bảng bên cạnh."""
    left = table_with_gaps([3, 4, 6], header_row=2)  # A:E, cột C trống
    right = {}
    for ref, val in table_with_gaps([3, 4], header_row=2).items():
        col, row = ref[0], ref[1:]
        right[chr(ord(col) + 6) + row] = val  # dời sang G:K, cột I trống
    v = left | right | {"A1": "BẢNG 1", "G1": "BẢNG 2"}
    merged = [(1, 1, 1, 5), (1, 7, 1, 11)]
    got = regions(v, merged)
    assert got == [("TABLE", "A1:E6"), ("TABLE", "G1:K4")]


def test_detect_regions_kind_enum() -> None:
    sheet = make_sheet(table_with_gaps([2, 3, 5]))
    assert all(r.kind is RegionKind.TABLE for r in detect_regions(sheet))
