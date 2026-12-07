"""Test bước làm sạch và chuẩn hóa (excel2md.transform.clean)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

import pytest

from excel2md.detect import Region, RegionKind, detect_regions
from excel2md.reader import Cell, Sheet, read_workbook
from excel2md.reader.models import compute_bounds
from excel2md.transform import (
    CleanTable,
    ColumnKind,
    FlatTable,
    clean_table,
    flatten_sheet,
)
from excel2md.transform.__main__ import main
from excel2md.transform.clean import (
    clean_text,
    decide_number_style,
    format_currency,
    formula_template,
    is_group_total_row,
    is_total_formula,
    is_total_label,
    parse_date_text,
    tokenize_number,
)

FIXTURES = Path(__file__).parent / "fixtures"
K = ColumnKind


def clean_fixture(name: str) -> CleanTable:
    sheet = read_workbook(FIXTURES / name).sheets[0]
    flats = flatten_sheet(sheet, detect_regions(sheet))
    assert len(flats) == 1
    return clean_table(flats[0], sheet)


def flat(columns: list[str], rows: list[list[Any]], first_row: int = 2) -> FlatTable:
    """FlatTable giả (không có sheet), dữ liệu bắt đầu ở dòng first_row."""
    n = len(rows)
    region = Region(
        RegionKind.TABLE, "Test", first_row - 1, 1, first_row + n - 1, len(columns)
    )
    return FlatTable(
        sheet_name="Test",
        region=region,
        columns=columns,
        rows=rows,
        header_rows=1,
        source_rows=list(range(first_row, first_row + n)),
    )


def col_values(table: CleanTable, name: str) -> list[Any]:
    j = table.column_names.index(name)
    return [row[j] for row in table.rows]


def column(table: CleanTable, name: str):
    return table.columns[table.column_names.index(name)]


# ============================== vn_formats.xlsx ==============================


@pytest.fixture(scope="module")
def vn() -> CleanTable:
    return clean_fixture("vn_formats.xlsx")


def test_vn_formats_string_money_uses_vn_separators(vn: CleanTable) -> None:
    assert col_values(vn, "Số tiền (chuỗi)") == [
        1000000,
        450000,
        1105650,
        325500,
        2500000.75,
    ]
    assert column(vn, "Số tiền (chuỗi)").kind is K.NUMBER


def test_vn_formats_string_and_real_columns_agree(vn: CleanTable) -> None:
    assert col_values(vn, "Số tiền (chuỗi)") == col_values(vn, "Số tiền (số)")
    assert col_values(vn, "Ngày (chuỗi)") == col_values(vn, "Ngày (ngày)")
    assert col_values(vn, "Tỉ lệ (chuỗi)") == pytest.approx(
        col_values(vn, "Tỉ lệ (số)")
    )


def test_vn_formats_dates_iso(vn: CleanTable) -> None:
    assert col_values(vn, "Ngày (chuỗi)") == [
        "2026-11-29",
        "2026-12-01",
        "2027-01-15",
        "2027-02-03",
        "2027-02-28",
    ]
    assert column(vn, "Ngày (chuỗi)").kind is K.DATE
    assert column(vn, "Ngày (ngày)").kind is K.DATE


def test_vn_formats_percent(vn: CleanTable) -> None:
    assert col_values(vn, "Tỉ lệ (chuỗi)") == pytest.approx(
        [0.125, 0.05, 0.045, 1.0, 0.0025]
    )
    assert column(vn, "Tỉ lệ (chuỗi)").kind is K.PERCENT
    # Cột số thật: kiểu phần trăm suy từ number_format "0.00%"
    assert column(vn, "Tỉ lệ (số)").kind is K.PERCENT
    assert column(vn, "Tỉ lệ (số)").number_format == "0.00%"


def test_vn_formats_text_and_stats(vn: CleanTable) -> None:
    assert column(vn, "Khoản mục").kind is K.TEXT
    assert column(vn, "Khoản mục").stats is None
    st = column(vn, "Số tiền (số)").stats
    assert st is not None
    assert (st.count, st.missing) == (5, 0)
    assert st.min == 325500
    assert st.max == 2500000.75
    assert st.sum == pytest.approx(5381150.75)
    assert st.mean == pytest.approx(5381150.75 / 5)
    assert vn.total_indices == []


# ============================== totals.xlsx ==============================


@pytest.fixture(scope="module")
def totals() -> CleanTable:
    return clean_fixture("totals.xlsx")


def test_totals_row_detected(totals: CleanTable) -> None:
    assert totals.total_source_rows == [6]
    assert totals.is_total(len(totals.rows) - 1)
    assert totals.rows[-1][0] == "Tổng cộng"


def test_totals_stats_exclude_total_row(totals: CleanTable) -> None:
    st = column(totals, "Lương cơ bản").stats
    assert st is not None
    assert st.count == 4
    assert st.sum == 55000000
    assert st.mean == 13750000
    assert (st.min, st.max) == (11000000, 16500000)
    # STT: dòng tổng chứa chữ nhưng không làm cột thành mixed
    assert column(totals, "STT").kind is K.INTEGER
    assert column(totals, "STT").stats.sum == 10


def test_totals_computed_column(totals: CleanTable) -> None:
    info = column(totals, "Thực lĩnh")
    assert info.formula == "=C{r}+D{r}"
    assert info.is_computed
    # Toàn công thức thiếu cache: kiểu suy từ number_format "#,##0", cột không bị bỏ
    assert info.kind is K.INTEGER
    assert info.empty == 4
    assert info.stats is not None and info.stats.count == 0
    assert column(totals, "Lương cơ bản").formula is None


def test_uncached_counted_separately(totals: CleanTable) -> None:
    # 4 ô "trống" của Thực lĩnh đều là công thức thiếu cache (dòng tổng không tính)
    assert column(totals, "Thực lĩnh").uncached == 4
    assert column(totals, "Lương cơ bản").uncached == 0


def test_total_row_by_sum_formula_only() -> None:
    """Dòng tổng không có chữ "Tổng" vẫn nhận ra nhờ công thức SUM phủ các dòng trên."""
    cells = {
        (1, 1): Cell(1, 1, "Tên"),
        (1, 2): Cell(1, 2, "Số"),
        (2, 1): Cell(2, 1, "A"),
        (2, 2): Cell(2, 2, 1, data_type="number"),
        (3, 1): Cell(3, 1, "B"),
        (3, 2): Cell(3, 2, 2, data_type="number"),
        (4, 2): Cell(4, 2, 3, formula="=SUBTOTAL(9,B2:B3)", data_type="number"),
    }
    n_rows, n_cols = compute_bounds(cells, [])
    sheet = Sheet("S", False, n_rows, n_cols, cells, [])
    table = clean_table(flatten_sheet(sheet, detect_regions(sheet))[0], sheet)
    assert table.total_source_rows == [4]
    assert column(table, "Số").stats.sum == 3


# ============================== Trường hợp biên ==============================


def test_null_markers_and_whitespace() -> None:
    t = clean_table(
        flat(
            ["Tên", "Số"],
            [
                ["\u00a0 Nguyễn   Văn\u00a0An \n\n", "1.000"],
                ["N/A", "3"],
                ["  Lê\r\n  Thị  ", "n/a"],
                ["—", "2.000"],
                ["x", "-"],
                ["N/A", " - "],  # trống hoàn toàn sau khi làm sạch -> bị bỏ
            ],
        )
    )
    assert t.source_rows == [2, 3, 4, 5, 6]
    assert col_values(t, "Tên") == ["Nguyễn Văn An", None, "Lê\nThị", None, "x"]
    assert col_values(t, "Số") == [1000, 3, None, 2000, None]
    assert column(t, "Số").empty == 2
    assert column(t, "Số").stats.missing == 2


def test_empty_rows_and_unnamed_columns_removed() -> None:
    t = clean_table(
        flat(
            ["A", "Cột_B", "Ghi chú"],
            [
                ["x", None, None],
                ["  ", " - ", None],
                ["y", "", None],
            ],
        )
    )
    # Cột không tên và không có dữ liệu bị bỏ; cột có tên thật được giữ dù trống
    assert t.column_names == ["A", "Ghi chú"]
    assert [c.source_col for c in t.columns] == [1, 3]
    # Dòng 3 trống hoàn toàn bị bỏ, giữ số dòng Excel gốc
    assert t.source_rows == [2, 4]
    assert t.rows == [["x", None], ["y", None]]


def test_all_empty_column_is_text() -> None:
    t = clean_table(flat(["A", "B"], [["x", None], ["y", "N/A"]]))
    assert column(t, "B").kind is K.TEXT
    assert column(t, "B").empty == 2


def test_currency_strings_and_metadata() -> None:
    t = clean_table(
        flat(
            ["Khoản", "Tiền"],
            [
                ["a", "1.000.000 đ"],
                ["b", "250.000 VNĐ"],
                ["c", "₫ 5.000"],
                ["d", "300"],
            ],
        )
    )
    assert col_values(t, "Tiền") == [1000000, 250000, 5000, 300]
    info = column(t, "Tiền")
    assert info.kind is K.CURRENCY
    assert info.currency == "VND"


def test_currency_from_header_name() -> None:
    t = clean_table(flat(["Đơn giá (VNĐ)"], [["85.000"], ["12.000"]]))
    assert column(t, "Đơn giá (VNĐ)").kind is K.CURRENCY
    assert column(t, "Đơn giá (VNĐ)").currency == "VND"


def test_column_level_separator_en_style() -> None:
    # "1,500" đứng riêng là mơ hồ; "2.25" và "1,000,000" cho thấy cột theo kiểu EN
    t = clean_table(flat(["X"], [["1,500"], ["2.25"], ["1,000,000"]]))
    assert col_values(t, "X") == [1500, 2.25, 1000000]
    assert column(t, "X").kind is K.NUMBER


def test_column_level_separator_ambiguous_defaults_vn() -> None:
    t = clean_table(flat(["X"], [["1.500"], ["2.000"], ["300"]]))
    assert col_values(t, "X") == [1500, 2000, 300]
    assert column(t, "X").kind is K.INTEGER


def test_same_string_different_columns() -> None:
    """Cùng chuỗi "1.500" nhưng hiểu khác nhau theo bằng chứng của từng cột."""
    t = clean_table(
        flat(["VN", "EN"], [["1.500", "1.500"], ["2,5", "2.75"], ["3.000.000", "4"]])
    )
    assert col_values(t, "VN") == [1500, 2.5, 3000000]
    assert col_values(t, "EN") == [1.5, 2.75, 4]


def test_leading_zero_codes_stay_text() -> None:
    t = clean_table(flat(["SĐT"], [["0912345678"], ["0987654321"]]))
    assert col_values(t, "SĐT") == ["0912345678", "0987654321"]
    assert column(t, "SĐT").kind is K.TEXT


def test_text_column_keeps_original_strings() -> None:
    t = clean_table(flat(["Mã"], [["A01"], ["B02"], ["C03"], ["D04"], ["123"]]))
    assert column(t, "Mã").kind is K.TEXT
    assert col_values(t, "Mã")[-1] == "123"


def test_mixed_column() -> None:
    t = clean_table(flat(["X"], [["1"], ["abc"], ["2"], ["xyz"]]))
    assert column(t, "X").kind is K.MIXED
    assert col_values(t, "X") == [1, "abc", 2, "xyz"]


def test_boolean_column() -> None:
    t = clean_table(flat(["B"], [[True], ["FALSE"], ["true"]]))
    assert column(t, "B").kind is K.BOOLEAN
    assert col_values(t, "B") == [True, False, True]


def test_datetime_values() -> None:
    t = clean_table(
        flat(
            ["Ngày"],
            [
                [dt.datetime(2026, 11, 29)],
                [dt.date(2026, 12, 1)],
                [dt.datetime(2026, 12, 2, 8, 30)],
                ["2026-12-03"],
            ],
        )
    )
    assert col_values(t, "Ngày") == [
        "2026-11-29",
        "2026-12-01",
        "2026-12-02 08:30",
        "2026-12-03",
    ]
    assert column(t, "Ngày").kind is K.DATE


def test_negative_and_percent_numbers() -> None:
    t = clean_table(flat(["X"], [["-1.000"], ["(2.500)"], ["−3"]]))
    assert col_values(t, "X") == [-1000, -2500, -3]


def test_total_label_without_sheet() -> None:
    t = clean_table(flat(["Tên", "Số"], [["a", 1], ["b", 2], ["TỔNG CỘNG:", 3]]))
    assert t.total_source_rows == [4]
    assert column(t, "Số").stats.sum == 3


# ============================== Hàm nhỏ ==============================


def test_clean_text() -> None:
    assert clean_text("\ufeff a\u00a0\u00a0b \r\n\r\n c\t ") == "a b\nc"
    # NFD -> NFC
    assert clean_text("Tiếng") == "Tiếng"


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("29/11/2026", "2026-11-29"),
        ("1/2/2026", "2026-02-01"),  # ngày trước
        ("12/25/2026", "2026-12-25"),  # số thứ 2 > 12 -> buộc phải là tháng trước
        ("05-06-26", "2026-06-05"),
        ("15.01.2027", "2027-01-15"),
        ("29/11/2026 08:30", "2026-11-29 08:30"),
        ("2026-11-29", "2026-11-29"),
        ("31/02/2026", None),
        ("1.000.000", None),
        ("abc", None),
    ],
)
def test_parse_date_text(text: str, expected: str | None) -> None:
    assert parse_date_text(text) == expected


@pytest.mark.parametrize(
    ("text", "core", "negative", "percent", "currency"),
    [
        ("1.000.000 đ", "1.000.000", False, False, "VND"),
        ("VND 5,000", "5,000", False, False, "VND"),
        ("$1,200.50", "1,200.50", False, False, "USD"),
        ("12,5%", "12,5", False, True, None),
        ("-7%", "7", True, True, None),
        ("1 000 000", "1000000", False, False, None),
    ],
)
def test_tokenize_number(
    text: str, core: str, negative: bool, percent: bool, currency: str | None
) -> None:
    tok = tokenize_number(text)
    assert tok is not None
    assert (tok.core, tok.negative, tok.percent, tok.currency) == (
        core,
        negative,
        percent,
        currency,
    )


@pytest.mark.parametrize("text", ["abc", "12a", "1.", "0123", "N/A", "1/2/2026", ""])
def test_tokenize_not_number(text: str) -> None:
    assert tokenize_number(text) is None


def test_decide_number_style() -> None:
    assert decide_number_style([]) == "vn"
    assert decide_number_style(["1.500"]) == "vn"
    assert decide_number_style(["1.5"]) == "en"
    assert decide_number_style(["1.000.000", "2.5"]) == "vn"  # hòa -> vn
    assert decide_number_style(["1,000,000", "2.5"]) == "en"
    assert decide_number_style(["1.234,5", "2,5"]) == "vn"


@pytest.mark.parametrize(
    ("fmt", "code"),
    [
        ("#,##0 ₫", "VND"),
        ('#,##0 "đ"', "VND"),
        ('#,##0 "VNĐ"', "VND"),
        ("[$₫-42A]#,##0", "VND"),
        ("[$$-409]#,##0.00", "USD"),
        ("$#,##0.00", "USD"),
        ("[$-42A]dd/mm/yyyy", None),
        ("#,##0", None),
        ("0.00%", None),
        ("General", None),
    ],
)
def test_format_currency(fmt: str, code: str | None) -> None:
    assert format_currency(fmt) == code


@pytest.mark.parametrize(
    "text",
    [
        "Tổng cộng",
        "TỔNG CỘNG",
        "tong cong",
        "Tổng",
        "Cộng:",
        "Cộng (A+B)",
        "Total",
        "Grand total",
        "Tổng số",
    ],
)
def test_total_labels(text: str) -> None:
    assert is_total_label(text)


@pytest.mark.parametrize(
    "text", ["Cộng tác viên", "Tổng hợp", "Totally", "Nguyễn Văn Tổng", None, 5]
)
def test_not_total_labels(text: Any) -> None:
    assert not is_total_label(text)


def test_is_total_formula() -> None:
    assert is_total_formula("=SUM(C2:C5)", 6, 2)
    assert is_total_formula("=sum($C$2:$C$5)", 6, 2)
    assert is_total_formula("=SUBTOTAL(9,C2:C5)", 6, 2)
    assert not is_total_formula("=SUM(C2:C5)", 4, 2)  # vùng chứa chính dòng đó
    # Vùng ở dưới nhưng nằm ngoài phần dữ liệu (bảng kết thúc ở dòng 5)
    assert not is_total_formula("=SUM(C7:C9)", 6, 2, 5)
    assert not is_total_formula("=C5+D5", 6, 2)
    assert not is_total_formula("=SUM(C2:E2)", 6, 2)  # cộng ngang 1 dòng
    assert not is_total_formula(None, 6, 2)


@pytest.mark.parametrize(
    ("formula", "row"),
    [
        ("=SUM(C2,C3,C4)", 6),  # ô rời
        ("=SUM(C2:C3,C5)", 6),  # vùng + ô rời
        ("=SUM(C:C)", 6),  # cả cột
        ("=SUM($C:$C)", 6),
        ("=SUM(C3:C10)", 2),  # dòng tổng đầu bảng
        ("=ROUND(SUM(C2:C5),0)", 6),  # lồng trong hàm khác
    ],
)
def test_is_total_formula_extended(formula: str, row: int) -> None:
    assert is_total_formula(formula, row, 2, 10)


@pytest.mark.parametrize(
    ("formula", "row"),
    [
        ("=SUM(Sheet2!C2:C5)", 6),  # sheet khác
        ("=SUM('Dữ liệu'!C2,'Dữ liệu'!C3)", 6),
        ("=SUM(C2,C8)", 6),  # vừa trên vừa dưới
        ("=SUM(C5)", 6),  # chỉ một ô
        ("=SUM(C20:C30)", 6),  # ngoài bảng
        ("=SUM(1,2)", 6),  # không tham chiếu ô
    ],
)
def test_is_total_formula_extended_negative(formula: str, row: int) -> None:
    assert not is_total_formula(formula, row, 2, 10)


def test_total_row_at_top_by_formula() -> None:
    """Dòng tổng nằm ngay dưới tiêu đề, công thức SUM phủ các dòng bên dưới."""
    cells = {
        (1, 1): Cell(1, 1, "Tên"),
        (1, 2): Cell(1, 2, "Số"),
        (2, 1): Cell(2, 1, "Cả năm"),
        (2, 2): Cell(2, 2, 6, formula="=SUM(B3:B5)", data_type="number"),
        (3, 1): Cell(3, 1, "A"),
        (3, 2): Cell(3, 2, 1, data_type="number"),
        (4, 1): Cell(4, 1, "B"),
        (4, 2): Cell(4, 2, 2, data_type="number"),
        (5, 1): Cell(5, 1, "C"),
        (5, 2): Cell(5, 2, 3, data_type="number"),
    }
    n_rows, n_cols = compute_bounds(cells, [])
    sheet = Sheet("S", False, n_rows, n_cols, cells, [])
    table = clean_table(flatten_sheet(sheet, detect_regions(sheet))[0], sheet)
    assert table.total_source_rows == [2]
    assert column(table, "Số").stats.sum == 6


# ============================== Lỗi Excel ==============================


def test_error_values_do_not_break_numeric_column() -> None:
    t = clean_table(
        flat(
            ["Tên", "Tỉ lệ"],
            [
                ["a", "10%"],
                ["b", "#DIV/0!"],
                ["c", "20%"],
                ["d", "#REF!"],
                ["e", "#N/A"],
            ],
        )
    )
    info = column(t, "Tỉ lệ")
    assert info.kind is K.PERCENT  # 3/5 ô là lỗi nhưng không làm cột thành mixed
    assert info.errors == 3
    assert info.empty == 0
    # Giữ nguyên chuỗi lỗi để AI thấy ô bị lỗi
    assert col_values(t, "Tỉ lệ") == [0.1, "#DIV/0!", 0.2, "#REF!", "#N/A"]
    assert info.stats.count == 2
    assert info.stats.sum == pytest.approx(0.3)
    assert info.stats.missing == 3


def test_error_values_from_sheet() -> None:
    """Ô lỗi đọc từ file (data_type="error") được xử lý như chuỗi lỗi."""
    cells = {
        (1, 1): Cell(1, 1, "Số"),
        (2, 1): Cell(2, 1, 10, data_type="number"),
        (3, 1): Cell(3, 1, "#VALUE!", formula="=A2/X", data_type="error"),
        (4, 1): Cell(4, 1, 30, data_type="number"),
    }
    n_rows, n_cols = compute_bounds(cells, [])
    sheet = Sheet("S", False, n_rows, n_cols, cells, [])
    table = clean_table(flatten_sheet(sheet, detect_regions(sheet))[0], sheet)
    info = column(table, "Số")
    assert info.kind is K.INTEGER
    assert info.errors == 1
    assert info.stats.sum == 40


def test_na_text_still_empty_but_hash_na_is_error() -> None:
    t = clean_table(
        flat(["Tên", "X"], [["a", "1"], ["b", "N/A"], ["c", "#N/A"], ["d", "2"]])
    )
    assert col_values(t, "X") == [1, None, "#N/A", 2]
    assert (column(t, "X").empty, column(t, "X").errors) == (1, 1)


def test_formula_template() -> None:
    assert formula_template("=C5+D5", 5) == "=C{r}+D{r}"
    assert formula_template("=C5*$B$1", 5) == "=C{r}*$B$1"
    assert formula_template('=IF(A5>0,"A5",B5)', 5) == '=IF(A{r}>0,"A5",B{r})'
    assert formula_template("=SUM(C2:C4)", 5) == "=SUM(C2:C4)"


def test_debug_command_clean(capsys: pytest.CaptureFixture[str]) -> None:
    assert main([str(FIXTURES / "totals.xlsx"), "--clean"]) == 0
    out = capsys.readouterr().out
    assert "dòng tổng: [6]" in out
    assert "Thực lĩnh: integer; công thức =C{r}+D{r}" in out
    assert "[6] (tổng)" in out


@pytest.mark.parametrize(
    "values",
    [
        ["Cộng nhóm Thiết bị điện", None, None, 608, 529],
        ["Tổng phòng Kế toán", "", 12_500_000.0],
        ["Cộng khối Đào tạo", "1.500.000", "12,5%"],  # CSV: số dạng chuỗi
    ],
)
def test_group_total_rows(values: list[Any]) -> None:
    assert is_group_total_row(values)


@pytest.mark.parametrize(
    "values",
    [
        ["Cộng tác viên", "Nguyễn Văn A", 5_000_000],  # dòng dữ liệu có ô chữ khác
        ["Tổng hợp", None, None],  # không có số
        ["Cộng", 5],  # một từ: đã do is_total_label xử lý
        ["Nguyễn Văn Tổng", 5],
        [
            None,
            "Cộng nhóm A",
            5,
        ],  # ô đầu có dữ liệu là chữ khác vị trí: vẫn xét ô đầu khác trống
    ],
)
def test_not_group_total_rows(values: list[Any]) -> None:
    if values[0] is None:  # ô đầu khác trống là "Cộng nhóm A" -> là dòng tổng
        assert is_group_total_row(values)
    else:
        assert not is_group_total_row(values)
