"""Test bước làm phẳng bảng (excel2md.transform): ô gộp, tiêu đề nhiều tầng."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

import pytest
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from excel2md.detect import Region, RegionKind, detect_regions
from excel2md.reader import Cell, Sheet, read_workbook
from excel2md.reader.models import compute_bounds
from excel2md.transform import (
    FlatTable,
    MergeMap,
    flatten_region,
    flatten_sheet,
    make_unique,
)
from excel2md.transform.__main__ import main
from excel2md.transform.headers import format_label

FIXTURES = Path(__file__).parent / "fixtures"
T = RegionKind.TABLE


def flat_fixture(name: str) -> list[FlatTable]:
    """Các bảng đã làm phẳng của sheet đầu tiên trong file mẫu."""
    sheet = read_workbook(FIXTURES / name).sheets[0]
    return flatten_sheet(sheet, detect_regions(sheet))


def make_sheet(
    values: dict[str, Any], merged: list[tuple[int, int, int, int]] | None = None
) -> Sheet:
    """Tạo Sheet giả từ dict {'B3': giá trị}."""
    cells: dict[tuple[int, int], Cell] = {}
    for ref, value in values.items():
        letters, row = coordinate_from_string(ref)
        col = column_index_from_string(letters)
        if isinstance(value, str):
            dtype = "string"
        elif isinstance(value, dt.date):
            dtype = "date"
        else:
            dtype = "number"
        cells[(row, col)] = Cell(row, col, value, data_type=dtype)
    merged = merged or []
    n_rows, n_cols = compute_bounds(cells, merged)
    return Sheet("Test", False, n_rows, n_cols, dict(sorted(cells.items())), merged)


def whole(sheet: Sheet) -> Region:
    """Region TABLE bao toàn bộ dữ liệu của sheet giả."""
    return Region(
        T, sheet.name, sheet.min_row, sheet.min_col, sheet.n_rows, sheet.n_cols
    )


# ---------- file mẫu ----------


def test_merged_header_two_levels() -> None:
    [t] = flat_fixture("merged_header.xlsx")
    assert t.region.ref == "A1:F7"
    assert t.header_rows == 2
    assert t.title is None and t.title_rows == 0
    assert t.columns == [
        "STT",
        "Họ và tên",
        "Học kỳ 1 - Giữa kỳ",
        "Học kỳ 1 - Cuối kỳ",
        "Học kỳ 2 - Giữa kỳ",
        "Học kỳ 2 - Cuối kỳ",
    ]
    assert t.source_rows == [3, 4, 5, 6, 7]
    assert t.rows[0] == [1, "Nguyễn Văn An", 7.0, 8.0, 7.5, 8.5]
    assert t.first_data_row == 3
    assert t.data_merges == []


def test_merged_rows_fill_down() -> None:
    [t] = flat_fixture("merged_rows.xlsx")
    assert t.header_rows == 1
    assert t.columns == ["Khoa", "Ngành", "Chỉ tiêu", "Số trúng tuyển"]
    assert t.source_rows == list(range(2, 11))
    faculties = [row[0] for row in t.rows]
    assert (
        faculties
        == ["Công nghệ thông tin"] * 3
        + ["Điện tử viễn thông"] * 2
        + ["Cơ học kỹ thuật"] * 4
    )
    assert t.rows[2] == ["Công nghệ thông tin", "Kỹ thuật phần mềm", 100, 102]
    # Gộp dọc không ghi vào metadata gộp ngang
    assert t.data_merges == []


def test_three_level_header_with_title() -> None:
    [t] = flat_fixture("three_level_header.xlsx")
    assert t.region.ref == "A1:K10"
    assert t.title == "BẢNG ĐIỂM CHI TIẾT NĂM HỌC 2025-2026"
    assert t.title_rows == 1
    assert t.header_rows == 3
    assert t.columns == [
        "STT",
        "Họ và tên",
        "Học kỳ 1 - Lý thuyết - Giữa kỳ",
        "Học kỳ 1 - Lý thuyết - Cuối kỳ",
        "Học kỳ 1 - Thực hành - Giữa kỳ",
        "Học kỳ 1 - Thực hành - Cuối kỳ",
        "Học kỳ 2 - Lý thuyết - Giữa kỳ",
        "Học kỳ 2 - Lý thuyết - Cuối kỳ",
        "Học kỳ 2 - Thực hành - Giữa kỳ",
        "Học kỳ 2 - Thực hành - Cuối kỳ",
        "Xếp loại",
    ]
    assert t.first_data_row == 5
    assert t.source_rows == list(range(5, 11))
    assert t.rows[2][0] == 3
    assert t.rows[2][-1] == "Xuất sắc"
    assert all(len(row) == len(t.columns) for row in t.rows)


def test_totals_horizontal_merge_in_data() -> None:
    [t] = flat_fixture("totals.xlsx")
    assert t.header_rows == 1
    assert t.source_rows == [2, 3, 4, 5, 6]
    total = t.rows[-1]
    assert total[0] == "Tổng cộng"
    assert total[1] is None  # cột còn lại của ô gộp để trống
    assert t.data_merges == [(6, 1, 6, 2)]


@pytest.mark.parametrize(
    ("name", "ref", "columns", "first_src"),
    [
        (
            "simple.xlsx",
            "A1:E9",
            ["STT", "Họ và tên", "Ngày sinh", "Lớp", "Điểm TB"],
            2,
        ),
        (
            "offset.xlsx",
            "C5:F10",
            ["Mã NV", "Họ và tên", "Phòng ban", "Lương cơ bản"],
            6,
        ),
        (
            "admin_form.xlsx",
            "A7:F13",
            ["STT", "Nội dung chi", "Đơn vị tính", "Số lượng", "Đơn giá", "Thành tiền"],
            8,
        ),
        (
            "vn_utf8_bom.csv",
            "A1:E7",
            ["Mã hàng", "Tên hàng", "Đơn vị tính", "Số lượng", "Đơn giá"],
            2,
        ),
    ],
)
def test_single_header_tables(
    name: str, ref: str, columns: list[str], first_src: int
) -> None:
    [t] = flat_fixture(name)
    assert t.region.ref == ref
    assert t.header_rows == 1
    assert t.title is None
    assert t.columns == columns
    assert t.source_rows[0] == first_src
    assert t.source_cols[0] == t.region.min_col


def test_multi_table_two_flat_tables() -> None:
    first, second = flat_fixture("multi_table.xlsx")
    assert first.columns == ["Tháng", "Doanh thu", "Chi phí"]
    assert second.columns == ["Chi nhánh", "Người phụ trách", "Số nhân viên"]
    assert second.source_rows == [8, 9, 10]


def test_all_text_table_keeps_one_header_row() -> None:
    sheet = read_workbook(FIXTURES / "multi_sheet.xlsx").sheet("Ghi chú nội bộ")
    [t] = flatten_sheet(sheet, detect_regions(sheet))
    assert t.header_rows == 1
    assert t.columns == ["Mục", "Nội dung"]
    assert len(t.rows) == 2


def test_flatten_sheet_skips_description() -> None:
    sheet = read_workbook(FIXTURES / "admin_form.xlsx").sheets[0]
    regions = detect_regions(sheet)
    assert any(r.kind is RegionKind.DESCRIPTION for r in regions)
    assert len(flatten_sheet(sheet, regions)) == 1


def test_description_region_rejected() -> None:
    sheet = make_sheet({"A1": "Ghi chú"})
    region = Region(RegionKind.DESCRIPTION, "Test", 1, 1, 1, 1, text="Ghi chú")
    with pytest.raises(ValueError):
        flatten_region(sheet, region)


# ---------- tên cột ----------


def test_unnamed_and_duplicate_columns() -> None:
    sheet = make_sheet(
        {
            "A1": "Tên",
            "C1": "Tên",
            "D1": "Tên",
            "A2": "x",
            "B2": 1,
            "C2": "y",
            "D2": "z",
            "A3": "u",
            "B3": 2,
            "C3": "v",
            "D3": "w",
        }
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.columns == ["Tên", "Cột_B", "Tên_2", "Tên_3"]


def test_make_unique_avoids_existing_suffix() -> None:
    assert make_unique(["A", "A_2", "A"]) == ["A", "A_2", "A_3"]


def test_header_label_whitespace_and_types() -> None:
    assert format_label("Họ và\n  tên ") == "Họ và tên"
    assert format_label(2025.0) == "2025"
    assert format_label(dt.datetime(2026, 11, 1)) == "01/11/2026"
    assert format_label(None) == ""


def test_vertical_merge_in_header_not_repeated() -> None:
    # A1:A2 gộp dọc "Mã", B1:C1 gộp ngang "Điểm"
    sheet = make_sheet(
        {
            "A1": "Mã",
            "B1": "Điểm",
            "B2": "Toán",
            "C2": "Văn",
            "A3": "SV1",
            "B3": 8,
            "C3": 7,
        },
        merged=[(1, 1, 2, 1), (1, 2, 1, 3)],
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.header_rows == 2
    assert t.columns == ["Mã", "Điểm - Toán", "Điểm - Văn"]


def test_repeated_label_in_tiers_not_duplicated() -> None:
    # Tầng dưới viết lặp lại chữ của tầng trên (không gộp) cũng chỉ giữ một lần
    sheet = make_sheet(
        {
            "A1": "Ghi chú",
            "B1": "Điểm",
            "C1": "Điểm",
            "A2": "Ghi chú",
            "B2": "Toán",
            "C2": "Văn",
            "A3": "a",
            "B3": 8,
            "C3": 7,
            "A4": "b",
            "B4": 9,
            "C4": 6,
        }
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.header_rows == 2
    assert t.columns == ["Ghi chú", "Điểm - Toán", "Điểm - Văn"]


# ---------- số tầng tiêu đề ----------


def test_header_capped_at_four_levels() -> None:
    values: dict[str, Any] = {}
    for r in range(1, 7):
        values[f"A{r}"] = f"T{r}"
        values[f"B{r}"] = f"U{r}"
    for r in range(7, 15):
        values[f"A{r}"] = r
        values[f"B{r}"] = r * 2
    # 6 dòng đầu là chữ, kiểu khác hẳn 8 dòng số bên dưới, nhưng tối đa 4 tầng
    sheet = make_sheet(values)
    t = flatten_region(sheet, whole(sheet))
    assert t.header_rows == 4
    assert t.columns[0] == "T1 - T2 - T3 - T4"
    assert t.source_rows[0] == 5


def test_header_keeps_one_data_row() -> None:
    sheet = make_sheet({"A1": "a", "B1": "b", "A2": "c", "B2": "d"})
    t = flatten_region(sheet, whole(sheet))
    assert t.header_rows == 1
    assert t.rows == [["c", "d"]]


def test_single_row_region() -> None:
    sheet = make_sheet({"A1": "a", "B1": "b"})
    t = flatten_region(sheet, whole(sheet))
    assert t.header_rows == 1
    assert t.rows == []
    assert t.source_rows == []


def test_second_row_numeric_is_data() -> None:
    sheet = make_sheet(
        {"A1": "Năm", "B1": "Số", "A2": 2024, "B2": 5, "A3": 2025, "B3": 6}
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.header_rows == 1


# ---------- tên bảng ----------


def test_unmerged_title_in_wide_region() -> None:
    sheet = make_sheet(
        {
            "A1": "DANH SÁCH NHÂN VIÊN",
            "A2": "Mã",
            "B2": "Tên",
            "C2": "Lương",
            "A3": "NV1",
            "B3": "An",
            "C3": 10,
            "A4": "NV2",
            "B4": "Bình",
            "C4": 12,
        }
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.title == "DANH SÁCH NHÂN VIÊN"
    assert t.title_rows == 1
    assert t.columns == ["Mã", "Tên", "Lương"]
    assert t.source_rows == [3, 4]


def test_title_and_subtitle() -> None:
    sheet = make_sheet(
        {
            "A1": "BÁO CÁO",
            "A2": "(Kèm theo công văn số 1)",
            "A3": "Mã",
            "B3": "Tên",
            "C3": "Số",
            "A4": "x",
            "B4": "y",
            "C4": 1,
            "A5": "z",
            "B5": "t",
            "C5": 2,
        },
        merged=[(1, 1, 1, 3), (2, 1, 2, 3)],
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.title == "BÁO CÁO\n(Kèm theo công văn số 1)"
    assert t.title_rows == 2
    assert t.header_rows == 1
    assert t.columns == ["Mã", "Tên", "Số"]
    assert t.first_data_row == 4


def test_partial_merge_is_group_header_not_title() -> None:
    # "Điểm" gộp B1:C1 (2/3 chiều rộng) là nhóm cột, không phải tên bảng
    sheet = make_sheet(
        {
            "A1": "Mã",
            "B1": "Điểm",
            "B2": "Toán",
            "C2": "Văn",
            "A3": "x",
            "B3": 1,
            "C3": 2,
        },
        merged=[(1, 1, 2, 1), (1, 2, 1, 3)],
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.title is None
    assert t.columns == ["Mã", "Điểm - Toán", "Điểm - Văn"]


def test_narrow_region_single_cell_not_title() -> None:
    # Vùng 2 cột, ô đơn không gộp ở dòng đầu: không tách tên bảng
    sheet = make_sheet({"A1": "Tên", "A2": "x", "B2": 1, "A3": "y", "B3": 2})
    t = flatten_region(sheet, whole(sheet))
    assert t.title is None
    assert t.columns == ["Tên", "Cột_B"]


def test_title_not_split_when_too_few_rows() -> None:
    sheet = make_sheet(
        {"A1": "TIÊU ĐỀ", "A2": "a", "B2": "b", "C2": "c"}, [(1, 1, 1, 3)]
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.title is None
    assert t.columns == ["TIÊU ĐỀ", "TIÊU ĐỀ_2", "TIÊU ĐỀ_3"]


# ---------- ô gộp trong phần dữ liệu ----------


def test_block_merge_in_data() -> None:
    # A3:B4 gộp khối: điền xuống ở cột A, cột B để trống, ghi metadata
    sheet = make_sheet(
        {
            "A1": "Nhóm",
            "B1": "Mục",
            "C1": "Số",
            "A3": "G1",
            "C3": 1,
            "C4": 2,
            "A5": "G2",
            "B5": "m",
            "C5": 3,
            "A2": "G0",
            "B2": "k",
            "C2": 0,
        },
        merged=[(3, 1, 4, 2)],
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.source_rows == [2, 3, 4, 5]
    assert t.rows[1] == ["G1", None, 1]
    assert t.rows[2] == ["G1", None, 2]
    assert t.data_merges == [(3, 1, 4, 2)]


def test_empty_rows_dropped_and_source_rows_kept() -> None:
    sheet = make_sheet({"A1": "a", "B1": "b", "A2": 1, "B2": 2, "A4": 3, "B4": 4})
    t = flatten_region(sheet, whole(sheet))
    assert t.rows == [[1, 2], [3, 4]]
    assert t.source_rows == [2, 4]


def test_merge_partially_outside_region() -> None:
    # Ô gộp ngang A3:C3 nhưng vùng chỉ là B1:C3: giá trị giữ ở cột đầu trong vùng (B)
    sheet = make_sheet(
        {"B1": "x", "C1": "y", "B2": 1, "C2": 2, "A3": "Tổng"}, merged=[(3, 1, 3, 3)]
    )
    region = Region(T, "Test", 1, 2, 3, 3)
    t = flatten_region(sheet, region)
    assert t.columns == ["x", "y"]
    assert t.rows == [[1, 2]]  # dòng 3 không có ô nào nằm trong vùng


def test_merge_map_lookup() -> None:
    sheet = make_sheet({"A1": "g"}, merged=[(1, 1, 3, 2), (5, 5, 5, 5)])
    merges = MergeMap(sheet.merged_ranges, Region(T, "Test", 1, 1, 10, 10))
    assert merges.range_at(3, 2) == (1, 1, 3, 2)
    assert merges.range_at(4, 1) is None
    assert merges.value_at(sheet, 2, 2) == "g"
    assert merges.ranges() == [(1, 1, 3, 2)]  # bỏ "gộp" 1 ô


# ---------- lệnh debug ----------


def test_cli_prints_tables(capsys: pytest.CaptureFixture[str]) -> None:
    assert main([str(FIXTURES / "three_level_header.xlsx"), "--rows", "2"]) == 0
    out = capsys.readouterr().out
    assert "Tên bảng: BẢNG ĐIỂM CHI TIẾT" in out
    assert "Học kỳ 2 - Thực hành - Cuối kỳ" in out
    assert "còn 4 dòng" in out


def test_cli_missing_file() -> None:
    assert main([str(FIXTURES / "khong_ton_tai.xlsx")]) == 1


# ---------- dòng nhóm "I. ..." gộp ngang (P7d) ----------


def _sectioned_sheet() -> Sheet:
    values: dict[str, Any] = {"A1": "Đơn vị", "B1": "Kế hoạch", "C1": "Thực hiện"}
    rows = [
        ("I. Khối Đào tạo", None, None),
        ("Khoa A", 10, 8),
        ("Khoa B", 20, 15),
        ("II. Khối Quản lý", None, None),
        ("Phòng C", 5, 5),
    ]
    for r, (a, b, c) in enumerate(rows, start=2):
        values[f"A{r}"] = a
        if b is not None:
            values[f"B{r}"], values[f"C{r}"] = b, c
    return make_sheet(values, merged=[(2, 1, 2, 3), (5, 1, 5, 3)])


def test_section_rows_become_group_column() -> None:
    sheet = _sectioned_sheet()
    t = flatten_region(sheet, whole(sheet))
    assert t.header_rows == 1  # dòng nhóm ngay dưới tiêu đề không phải tầng tiêu đề
    assert t.columns == ["Nhóm", "Đơn vị", "Kế hoạch", "Thực hiện"]
    assert t.rows == [
        ["I. Khối Đào tạo", "Khoa A", 10, 8],
        ["I. Khối Đào tạo", "Khoa B", 20, 15],
        ["II. Khối Quản lý", "Phòng C", 5, 5],
    ]
    assert t.source_rows == [3, 4, 6] and t.section_rows == [2, 5]
    assert t.source_cols == [0, 1, 2, 3]
    assert t.data_merges == []


def test_single_merged_row_or_name_only_row_is_not_section() -> None:
    # Một dòng gộp đơn lẻ: không phải cấu trúc nhóm
    sheet = make_sheet(
        {
            "A1": "Tên",
            "B1": "Số",
            "A2": "Ghi chú chung",
            "A3": "x",
            "B3": 1,
            "A4": "y",
            "B4": 2,
        },
        merged=[(2, 1, 2, 2)],
    )
    t = flatten_region(sheet, whole(sheet))
    assert t.columns[0] != "Nhóm" and t.section_rows == []
    # Dòng chỉ có tên (thiếu số liệu, không gộp, không đánh số) vẫn là dòng dữ liệu
    values = {"A1": "Tên", "B1": "Số", "C1": "Điểm", "A2": "An", "A3": "Bình", "B3": 1}
    values |= {"A4": "Chi", "C3": 2, "B5": 3, "A5": "Dũng", "C5": 4}
    sheet = make_sheet(values)
    t = flatten_region(sheet, whole(sheet))
    assert t.section_rows == [] and len(t.rows) == 4


def test_section_group_column_cleaned_and_queryable() -> None:
    from excel2md.ai import run_query
    from excel2md.export import Document
    from excel2md.export.models import SheetDoc
    from excel2md.transform import clean_table

    sheet = _sectioned_sheet()
    table = clean_table(flatten_region(sheet, whole(sheet)), sheet)
    doc = Document(
        source=Path("t.xlsx"), sheets=[SheetDoc("Test", False, tables=[table])]
    )
    r = run_query(
        doc,
        {
            "filters": [{"column": "Nhóm", "op": "contains", "value": "Đào tạo"}],
            "aggregate": {"op": "sum", "column": "Kế hoạch"},
        },
    )
    assert r["value"] == 30 and r["source_rows"] == [3, 4]
