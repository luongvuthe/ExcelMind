"""Test bước đọc file (excel2md.reader)."""

from __future__ import annotations

import datetime as dt
import io
import re
import shutil
import unicodedata
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.styles import PatternFill

from excel2md.reader import ReaderError, Workbook, read_workbook
from excel2md.reader.__main__ import format_summary, main
from excel2md.reader.csv_reader import guess_delimiter
from excel2md.reader.errors import OLE_MAGIC
from excel2md.reader.xls_reader import NO_FORMULA_WARNING, convert_merged

FIXTURES = Path(__file__).parent / "fixtures"


def fx(name: str) -> Path:
    return FIXTURES / name


def nfc(s: str) -> str:
    return unicodedata.normalize("NFC", s)


# ---------- số sheet, sheet ẩn, kích thước ----------


@pytest.mark.parametrize(
    ("name", "n_sheets"),
    [
        ("simple.xlsx", 1),
        ("offset.xlsx", 1),
        ("merged_header.xlsx", 1),
        ("merged_rows.xlsx", 1),
        ("multi_table.xlsx", 1),
        ("admin_form.xlsx", 1),
        ("totals.xlsx", 1),
        ("vn_formats.xlsx", 1),
        ("multi_sheet.xlsx", 3),
        ("vn_utf8_bom.csv", 1),
        ("vn_cp1258.csv", 1),
    ],
)
def test_sheet_count(name: str, n_sheets: int) -> None:
    wb = read_workbook(fx(name))
    assert isinstance(wb, Workbook)
    assert len(wb.sheets) == n_sheets
    assert all(s.cells for s in wb.sheets)


def test_hidden_sheet() -> None:
    wb = read_workbook(fx("multi_sheet.xlsx"))
    assert [s.name for s in wb.sheets] == ["Lớp CNTT1", "Lớp CNTT2", "Ghi chú nội bộ"]
    assert [s.hidden for s in wb.sheets] == [False, False, True]


@pytest.mark.parametrize(
    ("name", "used_range", "n_rows", "n_cols"),
    [
        ("simple.xlsx", "A1:E9", 9, 5),
        ("offset.xlsx", "C5:F10", 10, 6),
        ("multi_table.xlsx", "A1:C10", 10, 3),
        ("admin_form.xlsx", "A1:F22", 22, 6),
        ("totals.xlsx", "A1:E6", 6, 5),
    ],
)
def test_used_range(name: str, used_range: str, n_rows: int, n_cols: int) -> None:
    sheet = read_workbook(fx(name)).sheets[0]
    assert sheet.used_range == used_range
    assert (sheet.n_rows, sheet.n_cols) == (n_rows, n_cols)


def test_offset_has_no_cells_before_c5() -> None:
    sheet = read_workbook(fx("offset.xlsx")).sheets[0]
    assert all(r >= 5 and c >= 3 for r, c in sheet.cells)
    assert sheet.get(5, 3).value == "Mã NV"
    assert sheet.get(5, 3).ref == "C5"


def test_empty_row_between_tables_has_no_cells() -> None:
    sheet = read_workbook(fx("multi_table.xlsx")).sheets[0]
    assert not [k for k in sheet.cells if k[0] == 6]


def test_bloated_dimension_is_ignored(tmp_path: Path) -> None:
    """Ô trống có định dạng ở xa làm ws.max_row phình, reader không được tin vào đó."""
    path = tmp_path / "bloated.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Tên", "Tuổi"])
    ws.append(["An", 20])
    ws.cell(row=1000, column=30).fill = PatternFill("solid", fgColor="FFFF00")
    ws.cell(row=500, column=2, value="   ")  # chuỗi toàn khoảng trắng coi như trống
    wb.save(path)
    assert openpyxl.load_workbook(path).active.max_row == 1000

    sheet = read_workbook(path).sheets[0]
    assert (sheet.n_rows, sheet.n_cols) == (2, 2)
    assert len(sheet.cells) == 4


# ---------- ô gộp ----------


@pytest.mark.parametrize(
    ("name", "n_merged"),
    [
        ("simple.xlsx", 0),
        ("merged_header.xlsx", 4),
        ("merged_rows.xlsx", 3),
        ("admin_form.xlsx", 7),
        ("totals.xlsx", 1),
    ],
)
def test_merged_count(name: str, n_merged: int) -> None:
    assert len(read_workbook(fx(name)).sheets[0].merged_ranges) == n_merged


def test_merged_header_ranges() -> None:
    merged = read_workbook(fx("merged_header.xlsx")).sheets[0].merged_ranges
    assert set(merged) == {(1, 1, 2, 1), (1, 2, 2, 2), (1, 3, 1, 4), (1, 5, 1, 6)}


def test_merged_rows_vertical() -> None:
    merged = read_workbook(fx("merged_rows.xlsx")).sheets[0].merged_ranges
    assert merged == [(2, 1, 4, 1), (5, 1, 6, 1), (7, 1, 10, 1)]


def test_merged_range_extends_bounds() -> None:
    """A4:F4 chỉ có giá trị ở A4 nhưng vùng gộp vẫn trải tới cột F."""
    sheet = read_workbook(fx("admin_form.xlsx")).sheets[0]
    assert sheet.get(4, 6) is None
    assert sheet.n_cols == 6


def test_xls_merged_conversion() -> None:
    # xlrd: (rlo, rhi, clo, chi) từ 0, đầu cuối không tính; A1:A2 -> (0, 2, 0, 1)
    assert convert_merged(0, 2, 0, 1) == (1, 1, 2, 1)
    assert convert_merged(0, 1, 2, 4) == (1, 3, 1, 4)


# ---------- công thức và giá trị cache ----------


def test_sum_formula_without_cache() -> None:
    wb = read_workbook(fx("totals.xlsx"))
    sheet = wb.sheets[0]
    total = sheet.get(6, 5)
    assert total.formula == "=SUM(E2:E5)"
    assert total.value is None
    assert total.value_missing is True
    assert total.data_type == "unknown"
    assert sheet.get(6, 3).formula == "=SUM(C2:C5)"
    assert sheet.get(2, 5).formula == "=C2+D2"
    assert sum(c.value_missing for c in sheet.cells.values()) == 7
    # ô không có công thức thì không bị đánh dấu
    assert sheet.get(2, 3).value == 12500000
    assert sheet.get(2, 3).formula is None
    assert sheet.get(2, 3).value_missing is False
    assert sheet.get(2, 3).number_format == "#,##0"
    assert len(wb.warnings) == 1
    assert "7 ô công thức" in wb.warnings[0]
    assert "Lương tháng 11" in wb.warnings[0]


def test_formula_with_cached_value(tmp_path: Path) -> None:
    """Giả lập file đã lưu bằng Excel: chèn giá trị cache <v> vào XML."""
    raw = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 10
    ws["A2"] = 20
    ws["A3"] = "=SUM(A1:A2)"
    wb.save(raw)

    path = tmp_path / "cached.xlsx"
    with (
        zipfile.ZipFile(raw) as src,
        zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst,
    ):
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                data, n = re.subn(
                    rb"(<f>SUM\(A1:A2\)</f>)(<v\s*/>|<v></v>)?", rb"\1<v>30</v>", data
                )
                assert n == 1
            dst.writestr(info, data)

    result = read_workbook(path)
    cell = result.sheets[0].get(3, 1)
    assert cell.formula == "=SUM(A1:A2)"
    assert cell.value == 30
    assert cell.value_missing is False
    assert cell.data_type == "number"
    assert result.warnings == []


# ---------- kiểu dữ liệu, định dạng số ----------


def test_simple_types_and_formats() -> None:
    sheet = read_workbook(fx("simple.xlsx")).sheets[0]
    assert sheet.name == "Sinh viên"
    assert sheet.get(1, 2).value == "Họ và tên"
    dob = sheet.get(2, 3)
    assert isinstance(dob.value, dt.datetime)
    assert dob.value.date() == dt.date(2005, 3, 12)
    assert dob.data_type == "date"
    assert dob.number_format == "dd/mm/yyyy"
    score = sheet.get(2, 5)
    assert score.value == 8.25
    assert score.data_type == "number"
    assert score.number_format == "0.00"


def test_vn_formats_keeps_strings_and_formats() -> None:
    sheet = read_workbook(fx("vn_formats.xlsx")).sheets[0]
    assert sheet.get(2, 2).value == "1.000.000"
    assert sheet.get(2, 2).data_type == "string"
    assert sheet.get(2, 7).value == 0.125
    assert sheet.get(2, 7).number_format == "0.00%"
    assert sheet.get(2, 5).number_format == "#,##0.00"


# ---------- CSV ----------


def test_csv_cp1258_vietnamese() -> None:
    sheet = read_workbook(fx("vn_cp1258.csv")).sheets[0]
    assert sheet.name == "vn_cp1258"
    assert (sheet.n_rows, sheet.n_cols) == (7, 5)  # đoán đúng dấu ';'
    header = [sheet.get(1, c).value for c in range(1, 6)]
    assert header == ["Mã hàng", "Tên hàng", "Đơn vị tính", "Số lượng", "Đơn giá"]
    # chuỗi đã ở dạng NFC (cp1258 giải mã ra dấu tổ hợp)
    assert all(nfc(h) == h for h in header)
    assert sheet.get(2, 2).value == "Bút bi Thiên Long"
    assert sheet.get(4, 3).value == "Quyển"
    assert sheet.get(7, 2).value == "Bìa hồ sơ nhựa"


def test_csv_utf8_bom() -> None:
    sheet = read_workbook(fx("vn_utf8_bom.csv")).sheets[0]
    assert (sheet.n_rows, sheet.n_cols) == (7, 5)
    assert sheet.get(1, 1).value == "Mã hàng"  # không dính ký tự BOM
    assert sheet.get(6, 5).value == "650000"
    assert sheet.get(6, 5).data_type == "string"


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("a,b,c\n1,2,3\n4,5,6\n", ","),
        ("a;b;c\n1;2;3\n4;5;6\n", ";"),
        ("a\tb\tc\n1\t2\t3\n", "\t"),
        # số kiểu VN có dấu phẩy thập phân trong file phân cách bằng ';'
        ("Tên;Số tiền\nAn;1.000,5\nBình;2.500,75\nCường;300\n", ";"),
        ('"Nguyễn, An";20\n"Trần, Bình";21\n', ";"),
        ("chỉ một cột\ndòng 2\n", ","),
    ],
)
def test_guess_delimiter(text: str, expected: str) -> None:
    assert guess_delimiter(text) == expected


def test_csv_tab_file(tmp_path: Path) -> None:
    path = tmp_path / "tab.csv"
    path.write_text("Họ tên\tLớp\nAn\tK68\n", encoding="utf-8")
    sheet = read_workbook(path).sheets[0]
    assert sheet.get(2, 2).value == "K68"


def test_empty_csv(tmp_path: Path) -> None:
    path = tmp_path / "empty.csv"
    path.write_bytes(b"")
    wb = read_workbook(path)
    assert len(wb.sheets) == 1
    assert wb.sheets[0].cells == {}
    assert wb.sheets[0].used_range == ""
    assert wb.warnings


# ---------- .xls ----------


def _find_xls() -> list[Path]:
    return sorted(FIXTURES.glob("*.xls")) + sorted((FIXTURES / "real").glob("*.xls"))


@pytest.mark.skipif(
    not _find_xls(), reason="Chưa có file .xls mẫu trong tests/fixtures"
)
@pytest.mark.parametrize("path", _find_xls(), ids=lambda p: p.name)
def test_xls_files_readable(path: Path) -> None:
    wb = read_workbook(path)
    assert wb.sheets
    for s in wb.sheets:
        assert all(c.formula is None for c in s.cells.values())
        for min_r, min_c, max_r, max_c in s.merged_ranges:
            assert 1 <= min_r <= max_r and 1 <= min_c <= max_c
    if any(s.cells for s in wb.sheets):
        assert NO_FORMULA_WARNING in wb.warnings


# ---------- lỗi ----------


def _error(path: Path) -> str:
    with pytest.raises(ReaderError) as exc:
        read_workbook(path)
    return str(exc.value)


def test_missing_file(tmp_path: Path) -> None:
    assert "Không tìm thấy file" in _error(tmp_path / "khong_co.xlsx")


def test_directory(tmp_path: Path) -> None:
    assert "không phải là file" in _error(tmp_path)


def test_unsupported_extension(tmp_path: Path) -> None:
    path = tmp_path / "data.ods"
    path.write_bytes(b"abc")
    msg = _error(path)
    assert "Không hỗ trợ định dạng '.ods'" in msg
    assert ".xlsx" in msg


def test_corrupt_xlsx(tmp_path: Path) -> None:
    path = tmp_path / "hong.xlsx"
    path.write_bytes(b"day khong phai file excel" * 10)
    assert "bị hỏng" in _error(path)


def test_corrupt_zip_xlsx(tmp_path: Path) -> None:
    """File zip hợp lệ nhưng không có cấu trúc Excel."""
    path = tmp_path / "zip.xlsx"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("hello.txt", "xin chào")
    assert "bị hỏng" in _error(path)


def test_empty_xlsx(tmp_path: Path) -> None:
    path = tmp_path / "rong.xlsx"
    path.write_bytes(b"")
    assert "rỗng" in _error(path)


def test_password_protected_xlsx(tmp_path: Path) -> None:
    """xlsx có mật khẩu là file OLE chứa stream EncryptionInfo/EncryptedPackage."""
    path = tmp_path / "matkhau.xlsx"
    body = b"\x00" * 512 + "EncryptionInfo".encode("utf-16-le") + b"\x00" * 512
    path.write_bytes(OLE_MAGIC + body)
    assert "mật khẩu" in _error(path)


def test_xls_content_with_xlsx_extension(tmp_path: Path) -> None:
    path = tmp_path / "cu.xlsx"
    path.write_bytes(OLE_MAGIC + b"\x00" * 1024)
    assert "định dạng Excel cũ (.xls)" in _error(path)


def test_xlsx_content_with_xls_extension(tmp_path: Path) -> None:
    path = tmp_path / "nham.xls"
    shutil.copy(fx("simple.xlsx"), path)
    assert "nội dung là .xlsx" in _error(path)


def test_corrupt_xls(tmp_path: Path) -> None:
    path = tmp_path / "hong.xls"
    path.write_bytes(b"rac" * 100)
    assert "bị hỏng" in _error(path)


def test_excel_lock_file(tmp_path: Path) -> None:
    path = tmp_path / "~$bao_cao.xlsx"
    path.write_bytes(b"\x00" * 165)
    assert "file khóa tạm" in _error(path)


# ---------- lệnh debug ----------


def test_debug_command(capsys: pytest.CaptureFixture[str]) -> None:
    assert main([str(fx("multi_sheet.xlsx"))]) == 0
    out = capsys.readouterr().out
    assert "Số sheet: 3" in out
    assert "Sheet 'Ghi chú nội bộ' (ẨN)" in out


def test_debug_command_error(
    capsys: pytest.CaptureFixture[str], tmp_path: Path
) -> None:
    assert main([str(tmp_path / "x.xlsx")]) == 1
    assert "Không tìm thấy file" in capsys.readouterr().err


def test_format_summary_lists_merged_and_warnings() -> None:
    text = format_summary(read_workbook(fx("totals.xlsx")), max_cells=3)
    assert "Ô gộp (1): A6:B6" in text
    assert "Cảnh báo:" in text
    assert "A1: 'STT'" in text
