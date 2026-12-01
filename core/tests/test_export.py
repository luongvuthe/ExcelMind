"""Test pipeline, xuất Markdown và CLI (P5).

Test golden: so kết quả với tests/golden/<tên>.md, bỏ qua dòng "updated:" của front matter.
Sau khi duyệt thay đổi, cập nhật golden bằng:  uv run pytest --update-golden
"""

from __future__ import annotations

import re
import tomllib
from pathlib import Path

import pytest
import yaml
from typer.testing import CliRunner

from excel2md.cli import app, plan_outputs
from excel2md.detect import RegionKind
from excel2md.export import (
    ConvertOptions,
    escape_cell,
    format_number,
    format_value,
    render_markdown,
)
from excel2md.export.markdown import shown_indices
from excel2md.pipeline import build_document, convert
from excel2md.reader import Cell, Sheet, Workbook
from excel2md.reader.models import compute_bounds
from excel2md.transform import ColumnKind

FIXTURES = Path(__file__).parent / "fixtures"
GOLDEN = Path(__file__).parent / "golden"
FIXTURE_FILES = sorted(
    p.name for p in FIXTURES.iterdir() if p.suffix in {".xlsx", ".xls", ".csv"}
)
UPDATED_LINE = re.compile(r"^updated:.*$", re.MULTILINE)


def check_golden(name: str, text: str, update: bool) -> None:
    path = GOLDEN / f"{name}.md"
    if update:
        path.write_text(text, encoding="utf-8", newline="\n")
        return
    if not path.exists():
        pytest.fail(f"Chưa có golden {path.name}; chạy: uv run pytest --update-golden")
    expected = path.read_text(encoding="utf-8")
    assert UPDATED_LINE.sub("updated:", text) == UPDATED_LINE.sub("updated:", expected)


def front(text: str) -> dict:
    _, fm, _ = text.split("---\n", 2)
    return yaml.safe_load(fm)


# ------------------------------------------------------------ bảng lớn giả lập

LARGE_ROWS = 230


def large_workbook() -> Workbook:
    """Bảng 230 dòng (dòng 2-231) + dòng tổng 232 có SUM; một ô chứa | và xuống dòng."""
    cells: dict[tuple[int, int], Cell] = {}

    def put(r: int, c: int, value, **kw) -> None:
        cells[(r, c)] = Cell(r, c, value, **kw)

    for c, name in enumerate(["STT", "Mặt hàng", "Số lượng", "Tỉ lệ"], start=1):
        put(1, c, name)
    for i in range(1, LARGE_ROWS + 1):
        r = i + 1
        put(r, 1, i, data_type="number")
        put(r, 2, "Hàng A|B\nloại 2" if i == 3 else f"Hàng {i}")
        put(r, 3, i * 10, data_type="number")
        put(r, 4, (i % 10) / 100, number_format="0%", data_type="number")
    total = LARGE_ROWS + 2
    put(total, 1, "Tổng cộng")
    put(
        total,
        3,
        sum(i * 10 for i in range(1, LARGE_ROWS + 1)),
        formula=f"=SUM(C2:C{total - 1})",
        data_type="number",
    )
    n_rows, n_cols = compute_bounds(cells, [])
    sheet = Sheet("Kho", False, n_rows, n_cols, cells, [])
    return Workbook(Path("large_table.xlsx"), [sheet])


# ------------------------------------------------------------------ định dạng


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("a|b", "a\\|b"),
        ("dòng 1\ndòng 2", "dòng 1<br>dòng 2"),
        ("x\r\ny\rz", "x<br>y<br>z"),
        ("bình thường", "bình thường"),
    ],
)
def test_escape_cell(raw: str, expected: str) -> None:
    assert escape_cell(raw) == expected


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (1500000, "1500000"),
        (1500000.0, "1500000"),
        (12.5, "12.5"),
        (-0.07, "-0.07"),
        (1e-7, "0.0000001"),
        (1.5e20, "150000000000000000000"),
    ],
)
def test_format_number(value: float, expected: str) -> None:
    assert format_number(value) == expected


def test_format_value() -> None:
    assert format_value(None) == ""
    assert format_value(True) == "TRUE"
    assert format_value(False, ColumnKind.BOOLEAN) == "FALSE"
    assert format_value(0.07, ColumnKind.PERCENT) == "7%"
    assert format_value(0.125, ColumnKind.PERCENT) == "12.5%"
    assert format_value("#DIV/0!", ColumnKind.NUMBER) == "#DIV/0!"
    assert format_value("2026-11-29", ColumnKind.DATE) == "2026-11-29"


# ------------------------------------------------------------------- pipeline


def test_convert_document_structure() -> None:
    doc = convert(FIXTURES / "admin_form.xlsx")
    assert doc.source.name == "admin_form.xlsx"
    assert [s.name for s in doc.sheets] == ["Báo cáo"]
    sheet = doc.sheets[0]
    assert len(sheet.tables) == 1
    assert sheet.descriptions
    assert all(r.kind is RegionKind.DESCRIPTION for r in sheet.descriptions)
    # Cảnh báo của reader (công thức thiếu cache) được chuyển sang Document
    assert any("công thức" in w for w in doc.warnings)
    assert sheet.formulas == {}


def test_hidden_sheet_skipped_with_warning() -> None:
    doc = convert(FIXTURES / "multi_sheet.xlsx")
    assert "Ghi chú nội bộ" not in [s.name for s in doc.sheets]
    assert any("Ghi chú nội bộ" in w for w in doc.warnings)
    doc = convert(FIXTURES / "multi_sheet.xlsx", ConvertOptions(include_hidden=True))
    assert "Ghi chú nội bộ" in [s.name for s in doc.sheets]
    assert not any("Ghi chú nội bộ" in w for w in doc.warnings)


def test_include_formulas_collects_formulas() -> None:
    doc = convert(FIXTURES / "totals.xlsx", ConvertOptions(include_formulas=True))
    formulas = doc.sheets[0].formulas
    assert formulas[(2, 5)] == "=C2+D2"


def test_empty_sheet_warning() -> None:
    wb = Workbook(Path("empty.xlsx"), [Sheet("Trống", False, 0, 0)])
    doc = build_document(wb)
    assert doc.sheets[0].is_empty
    assert any("trống" in w for w in doc.warnings)
    assert "_(Sheet trống.)_" in render_markdown(doc)


def test_sheet_error_becomes_warning(monkeypatch: pytest.MonkeyPatch) -> None:
    def boom(*_args, **_kwargs):
        raise RuntimeError("hỏng")

    monkeypatch.setattr("excel2md.pipeline.detect_regions", boom)
    doc = convert(FIXTURES / "simple.xlsx")
    assert doc.sheets == []
    assert any("Không xử lý được sheet" in w for w in doc.warnings)


# ---------------------------------------------------------------- markdown


def test_front_matter_fields() -> None:
    text = render_markdown(convert(FIXTURES / "totals.xlsx"))
    fm = front(text)
    assert list(fm) == ["source", "updated", "sheets", "warnings"]
    assert fm["source"] == "totals.xlsx"
    assert fm["sheets"] == ["Lương tháng 11"]
    assert len(fm["warnings"]) == 1


def test_table_sections() -> None:
    text = render_markdown(convert(FIXTURES / "totals.xlsx"))
    assert "# Sheet: Lương tháng 11" in text
    assert "## Bảng 1 (vùng A1:E6)" in text
    assert (
        "| Thực lĩnh | integer | công thức: =C{r}+D{r}; 4 ô công thức chưa có kết quả tính sẵn |"
        in text
    )
    assert "Dữ liệu: (5 dòng, dòng 6 là dòng tổng)" in text
    assert "| Dòng | STT | Họ và tên |" in text
    assert "| 6 (tổng) | Tổng cộng |" in text
    assert "| 5 | 4 | Phạm Văn Ôn |" in text


def test_description_and_title() -> None:
    text = render_markdown(convert(FIXTURES / "admin_form.xlsx"))
    assert "> Thông tin mô tả: TRƯỜNG ĐẠI HỌC CÔNG NGHỆ" in text
    # Mô tả phía trên bảng đứng trước bảng, chữ ký đứng sau
    assert text.index("BÁO CÁO CHI TIÊU") < text.index("## Bảng 1")
    assert text.index("## Bảng 1") < text.index("Người lập biểu")
    text = render_markdown(convert(FIXTURES / "three_level_header.xlsx"))
    assert "## Bảng 1: BẢNG ĐIỂM CHI TIẾT NĂM HỌC 2025-2026 (vùng A1:K10)" in text


def test_include_formulas_rendering() -> None:
    doc = convert(FIXTURES / "totals.xlsx", ConvertOptions(include_formulas=True))
    text = render_markdown(doc)
    # Công thức thiếu cache: chỉ in công thức
    assert "| 2 | 1 | Nguyễn Thị Lan | 12500000 | 1500000 | =C2+D2 |" in text


def test_truncation() -> None:
    doc = build_document(large_workbook())
    table = doc.sheets[0].tables[0]
    assert len(table.rows) == LARGE_ROWS + 1
    shown = shown_indices(table, 200)
    assert shown is not None and len(shown) == 25
    assert shown_indices(table, 500) is None

    text = render_markdown(doc)
    assert "đã rút gọn" in text
    assert "dòng 232 là dòng tổng" in text
    assert "| 21 | 20 | Hàng 20 |" in text
    assert "| 22 | 21 |" not in text
    assert "| … | … | … | … | … |" in text
    assert "| 232 (tổng) | Tổng cộng |" in text
    assert "Hàng A\\|B<br>loại 2" in text
    assert "| Số lượng | 230 | 0 | 10 | 2300 | 1155 | 265650 |" in text
    # Không rút gọn khi max_rows đủ lớn
    full = render_markdown(doc, max_rows=1000)
    assert "đã rút gọn" not in full and "| 130 | 129 |" in full


def test_render_rejects_bad_max_rows() -> None:
    with pytest.raises(ValueError):
        render_markdown(convert(FIXTURES / "simple.xlsx"), max_rows=0)


# ------------------------------------------------------------------- golden


@pytest.mark.parametrize("name", FIXTURE_FILES)
def test_golden_fixtures(name: str, update_golden: bool) -> None:
    text = render_markdown(convert(FIXTURES / name))
    check_golden(Path(name).stem, text, update_golden)


def test_golden_options(update_golden: bool) -> None:
    opts = ConvertOptions(include_formulas=True, include_hidden=True)
    for name in ("multi_sheet.xlsx", "totals.xlsx"):
        text = render_markdown(convert(FIXTURES / name, opts))
        check_golden(f"{Path(name).stem}_options", text, update_golden)


def test_golden_large_table(update_golden: bool) -> None:
    text = render_markdown(build_document(large_workbook()))
    check_golden("large_table", text, update_golden)


def test_golden_ignores_updated(tmp_path: Path) -> None:
    doc = convert(FIXTURES / "simple.xlsx")
    a = render_markdown(doc)
    doc.updated = doc.updated.replace(year=2000)
    b = render_markdown(doc)
    assert a != b
    assert UPDATED_LINE.sub("", a) == UPDATED_LINE.sub("", b)


# ------------------------------------------------------------------------ CLI

runner = CliRunner()


def test_cli_convert_file(tmp_path: Path) -> None:
    out = tmp_path / "kq.md"
    result = runner.invoke(
        app, ["convert", str(FIXTURES / "totals.xlsx"), "--out", str(out)]
    )
    assert result.exit_code == 0, result.output
    assert "Đã ghi" in result.output
    text = out.read_text(encoding="utf-8")
    assert front(text)["source"] == "totals.xlsx"
    assert "\r\n" not in out.read_bytes().decode("utf-8")


def test_cli_options(tmp_path: Path) -> None:
    out = tmp_path / "multi.md"
    result = runner.invoke(
        app,
        [
            "convert",
            str(FIXTURES / "multi_sheet.xlsx"),
            "-o",
            str(out),
            "--include-hidden",
            "--include-formulas",
            "--max-rows",
            "2",
        ],
    )
    assert result.exit_code == 0, result.output
    text = out.read_text(encoding="utf-8")
    assert "# Sheet: Ghi chú nội bộ" in text
    assert "đã rút gọn" in text


def test_cli_convert_folder(tmp_path: Path) -> None:
    src = tmp_path / "in"
    (src / "sub").mkdir(parents=True)
    for name in ("simple.xlsx", "vn_utf8_bom.csv"):
        (src / name).write_bytes((FIXTURES / name).read_bytes())
    (src / "sub" / "totals.xlsx").write_bytes((FIXTURES / "totals.xlsx").read_bytes())
    (src / "~$simple.xlsx").write_bytes(b"lock")
    (src / "note.txt").write_text("x")
    out = tmp_path / "out"
    result = runner.invoke(app, ["convert", str(src), "--out", str(out)])
    assert result.exit_code == 0, result.output
    assert sorted(p.relative_to(out).as_posix() for p in out.rglob("*.md")) == [
        "simple.md",
        "sub/totals.md",
        "vn_utf8_bom.md",
    ]
    assert "Xong: 3/3" in result.output


def test_cli_default_output_next_to_source(tmp_path: Path) -> None:
    src = tmp_path / "simple.xlsx"
    src.write_bytes((FIXTURES / "simple.xlsx").read_bytes())
    result = runner.invoke(app, ["convert", str(src)])
    assert result.exit_code == 0, result.output
    assert (tmp_path / "simple.md").exists()


def test_plan_outputs_name_collision(tmp_path: Path) -> None:
    (tmp_path / "a.csv").write_text("x,y\n1,2\n", encoding="utf-8")
    (tmp_path / "a.xlsx").write_bytes((FIXTURES / "simple.xlsx").read_bytes())
    targets = [t.name for _, t in plan_outputs(tmp_path, None)]
    assert targets == ["a.md", "a.xlsx.md"]


def test_cli_errors(tmp_path: Path) -> None:
    result = runner.invoke(app, ["convert", str(tmp_path / "khong_co.xlsx")])
    assert result.exit_code == 1
    assert "Không tìm thấy" in result.output

    result = runner.invoke(app, ["convert", str(tmp_path)])
    assert result.exit_code == 1
    assert "không có file" in result.output

    bad = tmp_path / "hong.xlsx"
    bad.write_bytes(b"khong phai excel")
    result = runner.invoke(app, ["convert", str(bad)])
    assert result.exit_code == 1
    assert "Lỗi:" in result.output
    assert "Traceback" not in result.output


def test_entry_point_uses_run() -> None:
    # run() đặt stdout UTF-8 trước khi Typer in (--help lỗi cp1252 nếu gọi thẳng app)
    pyproject = tomllib.loads(
        (Path(__file__).parents[1] / "pyproject.toml").read_text(encoding="utf-8")
    )
    assert pyproject["project"]["scripts"]["excel2md"] == "excel2md.cli:run"


def test_cli_help_lists_convert() -> None:
    result = runner.invoke(app, ["--help"])
    assert result.exit_code == 0
    assert "convert" in result.output
