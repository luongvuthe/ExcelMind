"""Kiểm tra bộ file mẫu đã được sinh đầy đủ và mở được."""

from __future__ import annotations

import unicodedata
from pathlib import Path

import openpyxl
import pytest

FIXTURES_DIR = Path(__file__).parent / "fixtures"

EXPECTED_XLSX = [
    "simple.xlsx",
    "offset.xlsx",
    "merged_header.xlsx",
    "merged_rows.xlsx",
    "three_level_header.xlsx",
    "multi_table.xlsx",
    "admin_form.xlsx",
    "totals.xlsx",
    "vn_formats.xlsx",
    "multi_sheet.xlsx",
]
EXPECTED_CSV = ["vn_utf8_bom.csv", "vn_cp1258.csv"]

REGENERATE_HINT = "Chạy: uv run python tests/fixtures/generate_fixtures.py"


@pytest.mark.parametrize("name", EXPECTED_XLSX + EXPECTED_CSV)
def test_fixture_exists(name: str) -> None:
    path = FIXTURES_DIR / name
    assert path.is_file(), f"Thiếu file mẫu {name}. {REGENERATE_HINT}"
    assert path.stat().st_size > 0


@pytest.mark.parametrize("name", EXPECTED_XLSX)
def test_xlsx_opens(name: str) -> None:
    wb = openpyxl.load_workbook(FIXTURES_DIR / name)
    assert wb.worksheets


def test_multi_sheet_has_hidden_sheet() -> None:
    wb = openpyxl.load_workbook(FIXTURES_DIR / "multi_sheet.xlsx")
    states = [ws.sheet_state for ws in wb.worksheets]
    assert len(states) == 3
    assert states.count("hidden") == 1


def test_csv_encodings() -> None:
    bom = (FIXTURES_DIR / "vn_utf8_bom.csv").read_bytes()
    assert bom.startswith(b"\xef\xbb\xbf")
    assert "Tên hàng" in bom.decode("utf-8-sig")

    cp = (FIXTURES_DIR / "vn_cp1258.csv").read_bytes()
    with pytest.raises(UnicodeDecodeError):
        cp.decode("utf-8")
    # cp1258 lưu dấu thanh dạng tổ hợp, cần chuẩn hóa NFC trước khi so sánh
    assert "Mã hàng" in unicodedata.normalize("NFC", cp.decode("cp1258"))
