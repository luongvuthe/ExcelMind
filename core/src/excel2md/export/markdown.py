"""Xuất Document ra Markdown kèm schema, tối ưu cho AI đọc.

Bố cục: front matter YAML (source, updated, sheets, warnings); mỗi sheet "# Sheet: <tên>";
vùng mô tả "> Thông tin mô tả: ..."; mỗi bảng "## Bảng <n> (vùng A5:F42)" gồm bảng Cấu trúc,
dòng "Dữ liệu: (...)" và bảng dữ liệu có cột đầu "Dòng" (số dòng Excel gốc).

Giá trị in theo dạng máy đọc: số không có dấu phân cách hàng nghìn, thập phân dùng ".",
phần trăm "12.5%", ngày ISO, logic TRUE/FALSE, ô lỗi giữ nguyên ("#DIV/0!").
"""

from __future__ import annotations

import math
from decimal import Decimal
from typing import Any

import yaml

from excel2md.detect import Region
from excel2md.transform import CleanTable, ColumnInfo, ColumnKind

from .models import DEFAULT_MAX_ROWS, HEAD_ROWS, TAIL_ROWS, Document, SheetDoc

ROW_COLUMN = "Dòng"
ELLIPSIS = "…"
# Ghi sau số dòng Excel của dòng tổng trong cột "Dòng"
TOTAL_MARK = "(tổng)"
# Số chữ số thập phân tối đa khi in số trung bình trong bảng thống kê
MEAN_DIGITS = 4


# ---------------------------------------------------------------- định dạng ô


def escape_cell(text: str) -> str:
    """Thoát ký tự đặc biệt trong ô bảng Markdown: '|' -> '\\|', xuống dòng -> <br>."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text.replace("|", "\\|").replace("\n", "<br>")


def format_number(value: float) -> str:
    """In số dạng máy đọc, không dùng ký hiệu mũ: 1500000, 12.5, 0.07."""
    if isinstance(value, int):
        return str(value)
    if math.isnan(value) or math.isinf(value):
        return str(value)
    if value.is_integer() and abs(value) < 1e15:
        return str(int(value))
    text = repr(value)
    if "e" in text or "E" in text:
        text = format(Decimal(text), "f")
    return text


def format_value(value: Any, kind: ColumnKind | None = None) -> str:
    """Chuỗi hiển thị (chưa thoát ký tự) của một giá trị đã làm sạch."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        if kind is ColumnKind.PERCENT:
            # Làm tròn để tránh 0.07 * 100 = 7.000000000000001
            return format_number(round(value * 100, 10)) + "%"
        return format_number(value)
    return str(value)


def _formula_text(formula: str) -> str:
    return formula if formula.startswith("=") else f"={formula}"


def table_lines(header: list[str], rows: list[list[str]]) -> list[str]:
    """Dựng bảng Markdown; header và rows là chuỗi CHƯA thoát."""

    def line(cells: list[str]) -> str:
        return "| " + " | ".join(escape_cell(c) for c in cells) + " |"

    out = [line(header), "|" + "---|" * len(header)]
    out.extend(line(r) for r in rows)
    return out


# ------------------------------------------------------------------- các khối


def front_matter(doc: Document) -> list[str]:
    data = {
        "source": doc.source.name,
        "updated": doc.updated.isoformat(),
        "sheets": [s.name for s in doc.sheets],
        "warnings": list(doc.warnings),
    }
    body = yaml.safe_dump(
        data, allow_unicode=True, sort_keys=False, default_flow_style=False, width=1000
    )
    return ["---", *body.rstrip("\n").split("\n"), "---"]


def description_lines(region: Region) -> list[str]:
    lines = [ln.strip() for ln in (region.text or "").splitlines() if ln.strip()]
    if not lines:
        return []
    out = [f"> Thông tin mô tả: {lines[0]}"]
    out.extend(f"> {ln}" for ln in lines[1:])
    return out


def column_notes(col: ColumnInfo) -> str:
    notes: list[str] = []
    if col.currency:
        notes.append(f"đơn vị: {col.currency}")
    if col.formula:
        notes.append(f"công thức: {col.formula}")
    # Ô công thức thiếu cache không phải ô trống thật: ghi riêng để AI không kết luận sai
    blank = col.empty - col.uncached
    if blank:
        notes.append(f"{blank} ô trống")
    if col.uncached:
        notes.append(f"{col.uncached} ô công thức chưa có kết quả tính sẵn")
    if col.errors:
        notes.append(f"{col.errors} ô lỗi")
    return "; ".join(notes)


def structure_lines(table: CleanTable) -> list[str]:
    rows = [[c.name, c.kind.value, column_notes(c)] for c in table.columns]
    return ["Cấu trúc:", "", *table_lines(["Cột", "Kiểu", "Ghi chú"], rows)]


def shown_indices(table: CleanTable, max_rows: int) -> list[int] | None:
    """Chỉ số các dòng được in khi bảng bị rút gọn; None nếu in đủ.

    Giữ HEAD_ROWS dòng đầu, TAIL_ROWS dòng cuối và mọi dòng tổng.
    """
    n = len(table.rows)
    if n <= max_rows:
        return None
    keep = set(range(min(HEAD_ROWS, n))) | set(range(max(n - TAIL_ROWS, 0), n))
    keep |= set(table.total_indices)
    return sorted(keep)


def data_summary(table: CleanTable, shown: list[int] | None) -> str:
    parts = [f"{len(table.rows)} dòng"]
    totals = table.total_source_rows
    if totals:
        parts.append(f"dòng {', '.join(map(str, totals))} là dòng tổng")
    text = ", ".join(parts)
    if shown is not None:
        text += (
            f"; đã rút gọn: chỉ hiển thị {len(shown)}/{len(table.rows)} dòng "
            f"({HEAD_ROWS} dòng đầu, {TAIL_ROWS} dòng cuối và dòng tổng)"
        )
    return f"Dữ liệu: ({text})"


def _data_row(
    table: CleanTable, index: int, formulas: dict[tuple[int, int], str]
) -> list[str]:
    src = table.source_rows[index]
    # Đánh dấu dòng tổng ngay trong bảng để AI không cộng trùng
    cells = [f"{src} {TOTAL_MARK}" if table.is_total(index) else str(src)]
    for col, value in zip(table.columns, table.rows[index], strict=True):
        text = format_value(value, col.kind)
        formula = formulas.get((src, col.source_col))
        if formula is not None:
            formula = _formula_text(formula)
            text = f"{text} ({formula})" if text else formula
        cells.append(text)
    return cells


def data_lines(
    table: CleanTable, shown: list[int] | None, formulas: dict[tuple[int, int], str]
) -> list[str]:
    header = [ROW_COLUMN, *table.column_names]
    indices = shown if shown is not None else list(range(len(table.rows)))
    rows: list[list[str]] = []
    prev = -1
    for i in indices:
        if i != prev + 1:
            rows.append([ELLIPSIS] * len(header))
        rows.append(_data_row(table, i, formulas))
        prev = i
    return table_lines(header, rows)


def _stat(value: float | None, kind: ColumnKind, digits: int | None = None) -> str:
    if value is None:
        return ""
    if digits is not None and isinstance(value, float):
        value = round(value, digits)
    return format_value(value, kind)


def stats_lines(table: CleanTable) -> list[str]:
    """Bảng thống kê các cột số (không tính dòng tổng), dùng cho bảng rút gọn."""
    head = "Thống kê (tính trên toàn bộ dữ liệu, không tính dòng tổng):"
    rows: list[list[str]] = []
    for col in table.columns:
        st = col.stats
        if st is None or not st.count:
            continue
        # Phần trăm in sau khi nhân 100 nên giữ thêm 2 chữ số
        mean_digits = MEAN_DIGITS + (2 if col.kind is ColumnKind.PERCENT else 0)
        rows.append(
            [
                col.name,
                str(st.count),
                str(st.missing),
                _stat(st.min, col.kind),
                _stat(st.max, col.kind),
                _stat(st.mean, col.kind, mean_digits),
                # Cộng các tỉ lệ không có nghĩa nên bỏ trống tổng của cột phần trăm
                "" if col.kind is ColumnKind.PERCENT else _stat(st.sum, col.kind, 10),
            ]
        )
    if not rows:
        return [head, "", "(Không có cột số để thống kê.)"]
    header = [
        "Cột",
        "Số giá trị",
        "Trống",
        "Nhỏ nhất",
        "Lớn nhất",
        "Trung bình",
        "Tổng",
    ]
    return [head, "", *table_lines(header, rows)]


def table_section(
    table: CleanTable,
    number: int,
    max_rows: int,
    formulas: dict[tuple[int, int], str],
) -> list[str]:
    title = ""
    if table.title:
        title = ": " + " / ".join(
            ln.strip() for ln in table.title.splitlines() if ln.strip()
        )
    shown = shown_indices(table, max_rows)
    lines = [f"## Bảng {number}{title} (vùng {table.region.ref})", ""]
    lines += structure_lines(table)
    lines += ["", data_summary(table, shown), ""]
    lines += data_lines(table, shown, formulas)
    if shown is not None:
        lines += ["", *stats_lines(table)]
    return lines


def sheet_section(sheet: SheetDoc, max_rows: int) -> list[str]:
    lines = [f"# Sheet: {sheet.name}"]
    if sheet.hidden:
        lines += ["", "_(Sheet này đang bị ẩn trong Excel.)_"]
    if sheet.is_empty:
        lines += ["", "_(Sheet trống.)_"]
        return lines
    # Mô tả và bảng xếp theo vị trí trên sheet (trên xuống, trái sang phải)
    blocks: list[tuple[int, int, int, Region | CleanTable]] = [
        (r.min_row, r.min_col, 0, r) for r in sheet.descriptions
    ]
    blocks += [(t.region.min_row, t.region.min_col, 1, t) for t in sheet.tables]
    blocks.sort(key=lambda b: (b[0], b[1], b[2]))
    number = 0
    for *_, block in blocks:
        if isinstance(block, Region):
            desc = description_lines(block)
            if desc:
                lines += ["", *desc]
        else:
            number += 1
            lines += ["", *table_section(block, number, max_rows, sheet.formulas)]
    return lines


def render_markdown(doc: Document, max_rows: int = DEFAULT_MAX_ROWS) -> str:
    """Xuất Document thành chuỗi Markdown (kết thúc bằng một dấu xuống dòng)."""
    if max_rows < 1:
        raise ValueError("max_rows phải >= 1")
    lines = front_matter(doc)
    for sheet in doc.sheets:
        lines += ["", *sheet_section(sheet, max_rows)]
    return "\n".join(lines) + "\n"
