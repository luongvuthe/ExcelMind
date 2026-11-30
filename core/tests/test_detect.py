"""Test bước phát hiện vùng (excel2md.detect)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

import numpy as np
import pytest

from excel2md.detect import (
    Region,
    RegionKind,
    build_occupancy,
    classify_region,
    detect_regions,
    detect_workbook,
    find_boxes,
    merge_overlapping,
    region_text,
)
from excel2md.detect.__main__ import main
from excel2md.reader import Cell, Sheet, read_workbook
from excel2md.reader.models import compute_bounds

FIXTURES = Path(__file__).parent / "fixtures"
T, D = RegionKind.TABLE, RegionKind.DESCRIPTION


def summary(path: Path, **kw: Any) -> list[tuple[str, str]]:
    """Danh sách (loại, địa chỉ) của sheet đầu tiên."""
    wb = read_workbook(path)
    return [(r.kind.value, r.ref) for r in detect_regions(wb.sheets[0], **kw)]


def make_sheet(
    values: dict[str, Any], merged: list[tuple[int, int, int, int]] | None = None
) -> Sheet:
    """Tạo Sheet giả từ dict {'B3': giá trị}."""
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    cells: dict[tuple[int, int], Cell] = {}
    for ref, value in values.items():
        letters, row = coordinate_from_string(ref)
        col = column_index_from_string(letters)
        if isinstance(value, str):
            dtype = "string"
        elif isinstance(value, dt.datetime):
            dtype = "date"
        else:
            dtype = "number"
        cells[(row, col)] = Cell(row, col, value, data_type=dtype)
    merged = merged or []
    n_rows, n_cols = compute_bounds(cells, merged)
    return Sheet("Test", False, n_rows, n_cols, dict(sorted(cells.items())), merged)


# ---------- file mẫu ----------


def test_offset_one_table_at_c5() -> None:
    regions = detect_regions(read_workbook(FIXTURES / "offset.xlsx").sheets[0])
    assert len(regions) == 1
    r = regions[0]
    assert r.kind is T
    assert (r.min_row, r.min_col, r.max_row, r.max_col) == (5, 3, 10, 6)
    assert r.ref == "C5:F10"
    assert r.text is None
    assert r.sheet_name == "Nhân viên"


def test_multi_table_two_tables() -> None:
    assert summary(FIXTURES / "multi_table.xlsx") == [
        ("TABLE", "A1:C5"),
        ("TABLE", "A7:C10"),
    ]


def test_multi_table_min_blank_rows_2_joins() -> None:
    assert summary(FIXTURES / "multi_table.xlsx", min_blank_rows=2) == [
        ("TABLE", "A1:C10")
    ]


def test_admin_form_descriptions_and_one_table() -> None:
    regions = detect_regions(read_workbook(FIXTURES / "admin_form.xlsx").sheets[0])
    assert [(r.kind, r.ref) for r in regions] == [
        (D, "A1:F2"),
        (D, "A4:F5"),
        (T, "A7:F13"),
        (D, "D16:F18"),
        (D, "A17:A18"),
        (D, "A22"),
        (D, "D22"),
    ]
    assert sum(r.kind is T for r in regions) == 1
    texts = [r.text for r in regions if r.kind is D]
    assert texts[0] == (
        "TRƯỜNG ĐẠI HỌC CÔNG NGHỆ | CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n"
        "PHÒNG HÀNH CHÍNH - QUẢN TRỊ | Độc lập - Tự do - Hạnh phúc"
    )
    assert texts[2] == "Hà Nội, ngày 29 tháng 11 năm 2026\nTrưởng phòng\n(Ký, đóng dấu)"
    assert texts[3] == "Người lập biểu\n(Ký, ghi rõ họ tên)"


@pytest.mark.parametrize(
    ("name", "ref"),
    [
        ("simple.xlsx", "A1:E9"),
        ("merged_header.xlsx", "A1:F7"),
        ("merged_rows.xlsx", "A1:D10"),
        ("totals.xlsx", "A1:E6"),
        ("vn_formats.xlsx", "A1:G6"),
        ("vn_utf8_bom.csv", "A1:E7"),
        ("vn_cp1258.csv", "A1:E7"),
    ],
)
def test_single_table_fixtures(name: str, ref: str) -> None:
    assert summary(FIXTURES / name) == [("TABLE", ref)]


def test_multi_sheet_every_sheet_has_table() -> None:
    result = detect_workbook(read_workbook(FIXTURES / "multi_sheet.xlsx"))
    assert list(result) == ["Lớp CNTT1", "Lớp CNTT2", "Ghi chú nội bộ"]
    assert {name: [r.ref for r in rs] for name, rs in result.items()} == {
        "Lớp CNTT1": ["A1:C4"],
        "Lớp CNTT2": ["A1:C4"],
        "Ghi chú nội bộ": ["A1:B3"],
    }
    assert all(r.kind is T for rs in result.values() for r in rs)


# ---------- ma trận và vùng liền nhau ----------


def test_occupancy_fills_merged_range() -> None:
    sheet = make_sheet({"A1": "Tiêu đề", "A2": 1}, merged=[(1, 1, 1, 4)])
    grid = build_occupancy(sheet)
    assert grid.shape == (2, 4)
    assert grid[0].all()
    assert grid[1].tolist() == [True, False, False, False]


def test_empty_merged_range_ignored() -> None:
    # Vùng gộp không có dữ liệu (chỉ định dạng) không tạo vùng ảo
    sheet = make_sheet({"A1": "x", "B1": "y", "A2": 1, "B2": 2}, merged=[(4, 1, 4, 2)])
    assert [r.ref for r in detect_regions(sheet)] == ["A1:B2"]


def test_merged_cell_bridges_gap() -> None:
    # Tiêu đề gộp A1:D1 nối với dữ liệu ở D2 dù A2:C2 trống
    sheet = make_sheet({"A1": "Tiêu đề", "D2": 5}, merged=[(1, 1, 1, 4)])
    assert [r.ref for r in detect_regions(sheet)] == ["A1:D2"]


def test_diagonal_cells_connected() -> None:
    grid = np.zeros((3, 3), dtype=bool)
    grid[0, 0] = grid[1, 1] = grid[2, 2] = True
    assert find_boxes(grid) == [(1, 1, 3, 3)]


def test_blank_column_separates() -> None:
    grid = np.zeros((2, 5), dtype=bool)
    grid[:, 0:2] = True
    grid[:, 3:5] = True
    assert find_boxes(grid) == [(1, 1, 2, 2), (1, 4, 2, 5)]


def test_min_blank_rows_threshold() -> None:
    grid = np.zeros((7, 2), dtype=bool)
    grid[0:2] = True  # dòng 1-2
    grid[4:7] = True  # dòng 5-7, cách 2 dòng trống
    assert len(find_boxes(grid, min_blank_rows=1)) == 2
    assert len(find_boxes(grid, min_blank_rows=2)) == 2
    assert find_boxes(grid, min_blank_rows=3) == [(1, 1, 7, 2)]


def test_min_blank_rows_invalid() -> None:
    with pytest.raises(ValueError):
        find_boxes(np.ones((1, 1), dtype=bool), min_blank_rows=0)


def test_empty_grid_and_empty_sheet() -> None:
    assert find_boxes(np.zeros((0, 0), dtype=bool)) == []
    assert detect_regions(Sheet("Trống", False, 0, 0)) == []


def test_merge_overlapping_boxes_chain() -> None:
    # A chồng B, (A+B) chồng C nhưng A không chồng C trực tiếp
    boxes = [(1, 1, 3, 3), (3, 3, 5, 5), (5, 5, 8, 8), (10, 1, 11, 2)]
    assert sorted(merge_overlapping(boxes)) == [(1, 1, 8, 8), (10, 1, 11, 2)]


def test_overlapping_components_merged_in_detection() -> None:
    # Hình chữ L bao quanh một ô lẻ không liền kề: bbox chồng nhau -> 1 vùng
    grid = np.zeros((5, 5), dtype=bool)
    grid[0, :] = True
    grid[:, 0] = True
    grid[2, 2] = True
    assert find_boxes(grid) == [(1, 1, 5, 5)]


def test_reading_order() -> None:
    sheet = make_sheet(
        {"E1": "x", "F1": "y", "E2": 1, "F2": 2, "A1": "a", "B1": "b", "A2": 3, "B2": 4}
    )
    assert [r.ref for r in detect_regions(sheet)] == ["A1:B2", "E1:F2"]


# ---------- phân loại ----------


def _kind(values: dict[str, Any], merged: list | None = None) -> RegionKind:
    sheet = make_sheet(values, merged)
    return classify_region(sheet, 1, 1, sheet.n_rows, sheet.n_cols)


def test_classify_single_text_row_is_description() -> None:
    assert _kind({"A1": "Ghi chú:", "B1": "số liệu tạm tính"}) is D


def test_classify_single_text_column_is_description() -> None:
    assert _kind({"A1": "Dòng 1", "A2": "Dòng 2", "A3": "Dòng 3"}) is D


def test_classify_single_numeric_row_is_table() -> None:
    assert _kind({"A1": 1, "B1": 2, "C1": 3}) is T


def test_classify_wide_merges_is_description() -> None:
    values = {"A1": "BÁO CÁO TỔNG HỢP", "A2": "Quý III"}
    merged = [(1, 1, 1, 5), (2, 1, 2, 5)]
    sheet = make_sheet(values, merged)
    assert classify_region(sheet, 1, 1, 2, 5) is D


def test_classify_narrow_merge_header_is_table() -> None:
    # Tiêu đề gộp 2 cột (C1:D1) không phải "gộp rộng"
    sheet = read_workbook(FIXTURES / "merged_header.xlsx").sheets[0]
    assert classify_region(sheet, 1, 1, 7, 6) is T


@pytest.mark.parametrize(
    "keyword",
    ["CỘNG HÒA XÃ HỘI CHỦ NGHĨA", "Độc lập - Tự do", "Người lập", "Ký tên"],
)
def test_classify_keyword_is_description(keyword: str) -> None:
    values = {"A1": keyword, "B1": "x", "A2": "y", "B2": "z"}
    assert _kind(values) is D


def test_classify_keyword_ignored_in_large_table() -> None:
    values: dict[str, Any] = {"A1": "Vai trò", "B1": "Số lượng"}
    for r in range(2, 12):
        values[f"A{r}"] = "Người lập" if r == 2 else f"Vai trò {r}"
        values[f"B{r}"] = r
    assert _kind(values) is T


def test_classify_repeating_columns_is_table() -> None:
    values = {"A1": "Tên", "B1": "Tuổi", "A2": "An", "B2": 20, "A3": "Bình", "B3": 21}
    assert _kind(values) is T


def test_classify_sparse_text_is_description() -> None:
    # Khối chữ rời rạc kiểu chữ ký 2 bên, không có cấu trúc cột
    values = {"A1": "Bên A", "C2": "Bên B", "B3": "đại diện"}
    sheet = make_sheet(values)
    assert classify_region(sheet, 1, 1, 3, 3) is D


def test_region_text_formats_values() -> None:
    sheet = make_sheet({"A1": "Ngày", "B1": dt.datetime(2026, 11, 29), "A2": 5})
    assert region_text(sheet, 1, 1, 2, 2) == "Ngày | 29/11/2026\n5"


def test_region_ref_single_cell() -> None:
    r = Region(D, "S", 22, 1, 22, 1)
    assert r.ref == "A22"
    assert (r.n_rows, r.n_cols) == (1, 1)


# ---------- lệnh debug ----------


def test_cli_prints_a1_ranges(capsys: pytest.CaptureFixture[str]) -> None:
    assert main([str(FIXTURES / "admin_form.xlsx")]) == 0
    out = capsys.readouterr().out
    assert "TABLE" in out and "A7:F13" in out
    assert "DESCRIPTION" in out and "A1:F2" in out


def test_cli_min_blank_rows(capsys: pytest.CaptureFixture[str]) -> None:
    assert main([str(FIXTURES / "multi_table.xlsx"), "--min-blank-rows", "2"]) == 0
    assert "A1:C10" in capsys.readouterr().out


def test_cli_missing_file(capsys: pytest.CaptureFixture[str]) -> None:
    assert main([str(FIXTURES / "khong_ton_tai.xlsx")]) == 1
    assert "Lỗi" in capsys.readouterr().err
