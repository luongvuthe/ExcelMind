"""Bước (b): trình bày dữ liệu gốc vào Excel/CSV theo các đặc điểm bố cục.

Mỗi hàm ghi trả về "placement": vị trí (sheet, dòng, cột) của từng ô dữ liệu gốc và của
dòng cộng/tổng, để verify.py đọc lại so sánh và sample_for_review.py in vùng ô liên quan.
"""

from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from datetime import date, datetime

import numpy as np
import pandas as pd
from common import encode_cp1258, fmt_vn_date, fmt_vn_number, round_half_up
from domains import Col, Dataset, apply_formulas, eval_formula, formula_keys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

BOLD = Font(bold=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
FIXED_TIME = datetime(2025, 12, 1, 8, 0, 0)
ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X"]
SIDE_NOTES = [
    "Ghi chú:",
    "(*) Số liệu tạm tính, chờ quyết toán",
    "(**) Đã đối chiếu với sổ chi tiết",
    "Số liệu điều chỉnh theo công văn số 125/CV-TC",
]


@dataclass
class Spec:
    """Cách trình bày một file."""

    features: tuple[str, ...]
    header_levels: int = 1
    orientation: str = "vertical"  # multi_table: vertical | horizontal
    money_suffix: bool = False  # vn_formats: thêm " đ" sau số tiền
    encoding: str = "utf-8-sig"  # csv: utf-8-sig | cp1258
    formulas: bool = True  # ghi cột tính toán bằng công thức
    total_formulas: bool = True  # dòng cộng/tổng dùng SUM (False khi không có Excel)

    def has(self, f: str) -> bool:
        return f in self.features

    @property
    def vn(self) -> bool:
        return self.has("vn_formats")


# ------------------------------------------------------------ giá trị từng ô
def cell_value(col: Col, v, spec: Spec):
    """(giá trị ghi vào ô, number_format) cho file xlsx."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return None, None
    if col.kind in ("text", "code"):
        return str(v), None
    if spec.vn:
        return text_value(col, v, spec), None
    if col.kind == "date":
        return datetime(v.year, v.month, v.day), "dd/mm/yyyy"
    if col.kind in ("int", "money"):
        return int(v), "#,##0"
    if col.kind == "float":
        return float(v), "0." + "0" * col.decimals
    if col.kind == "percent":
        return float(v), "0." + "0" * col.decimals + "%"
    raise ValueError(col.kind)


def text_value(col: Col, v, spec: Spec) -> str:
    """Giá trị dạng chuỗi (CSV, hoặc xlsx có vn_formats)."""
    if v is None:
        return ""
    if col.kind in ("text", "code"):
        return str(v)
    if spec.vn:
        if col.kind == "date":
            return fmt_vn_date(v)
        if col.kind in ("int", "money"):
            s = fmt_vn_number(int(v), 0)
            return s + " đ" if col.kind == "money" and spec.money_suffix else s
        if col.kind == "float":
            return fmt_vn_number(v, col.decimals)
        if col.kind == "percent":
            return fmt_vn_number(float(v) * 100, col.decimals) + "%"
    else:
        if col.kind == "date":
            return v.isoformat()
        if col.kind in ("int", "money"):
            return str(int(v))
        if col.kind == "float":
            return f"{round_half_up(v, col.decimals):.{col.decimals}f}"
        if col.kind == "percent":
            return f"{round_half_up(float(v) * 100, col.decimals):.{col.decimals}f}%"
    raise ValueError(col.kind)


# ------------------------------------------------------------ dòng cộng/tổng
def total_values(cols: list[Col], df: pd.DataFrame) -> dict[str, float]:
    """Giá trị đúng của một dòng cộng (theo dữ liệu gốc)."""
    vals: dict[str, float] = {}
    for c in cols:
        if c.total_mode == "sum":
            s = df[c.key].sum()
            vals[c.key] = int(s) if c.kind in ("int", "money") else float(s)
    for c in cols:
        if c.total_mode == "row":
            vals[c.key] = eval_formula(c, vals)
    return vals


def display_cols(ds: Dataset, show_group: bool, merged_group: bool) -> list[Col]:
    cols = [c for c in ds.cols if show_group or c.role != "group"]
    if merged_group:
        g = ds.group_col
        cols = [g] + [c for c in cols if c is not g]
    return cols


# ------------------------------------------------------------ tiêu đề cột
def write_header(
    ws: Worksheet, top: int, positions: list[int], headers: list, n: int
) -> None:
    """Ghi tiêu đề n tầng; nhánh trùng tiền tố gộp ngang, lá ngắn gộp dọc xuống đáy."""
    for lvl in range(n):
        j = 0
        while j < len(positions):
            h = headers[j]
            if h is None or lvl >= len(h):
                j += 1
                continue
            cell = ws.cell(top + lvl, positions[j], h[lvl])
            cell.font, cell.alignment = BOLD, CENTER
            if lvl == len(h) - 1:
                if lvl < n - 1:
                    ws.merge_cells(
                        start_row=top + lvl, start_column=positions[j],
                        end_row=top + n - 1, end_column=positions[j],
                    )  # fmt: skip
                j += 1
                continue
            k = j
            while (
                k + 1 < len(positions)
                and headers[k + 1] is not None
                and len(headers[k + 1]) > lvl + 1
                and headers[k + 1][: lvl + 1] == h[: lvl + 1]
                and positions[k + 1] == positions[k] + 1
            ):
                k += 1
            if k > j:
                ws.merge_cells(
                    start_row=top + lvl, start_column=positions[j],
                    end_row=top + lvl, end_column=positions[k],
                )  # fmt: skip
            j = k + 1


def merge_title(
    ws: Worksheet, row: int, left: int, right: int, text: str, bold=True
) -> None:
    cell = ws.cell(row, left, text)
    cell.font = Font(bold=bold)
    cell.alignment = Alignment(horizontal="center")
    if right > left:
        ws.merge_cells(start_row=row, start_column=left, end_row=row, end_column=right)


# ------------------------------------------------------------ một bảng xlsx
def write_block(
    ws: Worksheet,
    ds: Dataset,
    cols: list[Col],
    df: pd.DataFrame,
    spec: Spec,
    rng: np.random.Generator,
    *,
    top: int,
    left: int,
    title: str | None = None,
    merged_group: bool = False,
    totals: bool = False,
    grand: bool = False,
    noise: bool = False,
    header_levels: int = 1,
    group_key: str | None = None,
    table: str = "main",
    sections: bool = False,
) -> dict:
    """Ghi một bảng; trả về placement của bảng (rows: chỉ số dòng gốc -> dòng Excel)."""
    layout: list[Col | None] = list(cols)
    if noise and len(cols) > 3:
        layout.insert(2, None)  # cột trống chen giữa
    positions = [left + i for i in range(len(layout))]
    right = positions[-1]
    colpos = {c.key: p for c, p in zip(layout, positions, strict=True) if c is not None}
    block = {
        "table": table,
        "sheet": ws.title,
        "cols": colpos,
        "rows": {},
        "totals": [],
    }
    r = top
    if title:
        merge_title(ws, r, left, right, title)
        block["title_row"] = r
        r += 1
    headers = [c.header(header_levels) if c is not None else None for c in layout]
    write_header(ws, r, positions, headers, header_levels)
    block["header_rows"] = [r, r + header_levels - 1]
    r += header_levels

    group_key = group_key or ds.group_col.key
    groups = list(dict.fromkeys(df[group_key])) if group_key in df else [None]
    # vị trí chèn dòng trống (noise)
    blank_after: set = set()
    if noise:
        if merged_group or totals:
            cand = groups[:-1]
            blank_after = {
                ("g", g)
                for g in rng.choice(cand, size=min(2, len(cand)), replace=False)
            }
        else:
            cand = list(df.index[:-1])
            k = min(len(cand), int(rng.integers(1, 4)))
            blank_after = {("r", i) for i in rng.choice(cand, size=k, replace=False)}

    label_end = next(
        (p for c, p in zip(layout, positions, strict=True) if c and c.numeric), right
    )
    first_label = positions[0]
    sub_rows: list[int] = []
    for gi, g in enumerate(groups):
        sub = df if g is None else df[df[group_key] == g]
        if sections and g is not None:
            # dòng nhóm gộp ngang cả bảng (ví dụ "I. Khu vực Miền Bắc") thay cho cột nhóm
            text = f"{ROMAN[gi]}. {ds.group_title.format(g=g)}"
            cell = ws.cell(r, left, text)
            cell.font = BOLD
            ws.merge_cells(start_row=r, start_column=left, end_row=r, end_column=right)
            block.setdefault("sections", []).append({"row": r, "label": text})
            r += 1
        start = r
        for k, (idx, row) in enumerate(sub.iterrows()):
            for c in cols:
                p = colpos[c.key]
                if merged_group and c.key == group_key and k > 0:
                    continue
                write_cell(ws, r, p, c, row, colpos, spec)
            block["rows"][int(idx)] = r
            r += 1
            if ("r", idx) in blank_after:
                r += 1
        end = r - 1
        if merged_group and end > start:
            p = colpos[group_key]
            ws.merge_cells(start_row=start, start_column=p, end_row=end, end_column=p)
            ws.cell(start, p).alignment = Alignment(vertical="center")
        if totals:
            label = "Cộng" if not grand else f"Cộng {ds.gp(g)}"
            vals = total_values(cols, sub)
            write_total(ws, r, cols, colpos, vals, spec, label, first_label, label_end,
                        sums={c.key: (start, end) for c in cols})  # fmt: skip
            block["totals"].append({"row": r, "label": label, "values": vals})
            sub_rows.append(r)
            r += 1
        if ("g", g) in blank_after:
            r += 1
    if totals and grand:
        vals = total_values(cols, df)
        write_total(ws, r, cols, colpos, vals, spec, "Tổng cộng", first_label, label_end,
                    parts=sub_rows)  # fmt: skip
        block["totals"].append({"row": r, "label": "Tổng cộng", "values": vals})
        r += 1
    block["ref"] = [top, left, r - 1, right]
    return block


def write_cell(ws, r, p, c: Col, row, colpos, spec: Spec) -> None:
    if c.formula and spec.formulas and not spec.vn:
        refs = {k: f"{get_column_letter(colpos[k])}{r}" for k in formula_keys(c)}
        expr = c.formula.format(**refs)
        if c.round is not None:
            expr = f"ROUND({expr},{c.round})"
        cell = ws.cell(r, p, "=" + expr)
        _, fmt = cell_value(c, row[c.key], spec)
    else:
        v, fmt = cell_value(c, row[c.key], spec)
        cell = ws.cell(r, p, v)
    if fmt:
        cell.number_format = fmt


def write_total(
    ws,
    r,
    cols,
    colpos,
    vals,
    spec: Spec,
    label,
    lab_left,
    lab_end,
    *,
    sums=None,
    parts=None,
):
    """Dòng cộng: nhãn gộp qua các cột chữ đầu bảng, cột số dùng SUM hoặc công thức dòng."""
    cell = ws.cell(r, lab_left, label)
    cell.font = BOLD
    if lab_end - 1 > lab_left:
        ws.merge_cells(
            start_row=r, start_column=lab_left, end_row=r, end_column=lab_end - 1
        )
    use_formula = spec.total_formulas and not spec.vn
    for c in cols:
        mode = c.total_mode
        if mode is None:
            continue
        p = colpos[c.key]
        L = get_column_letter(p)
        if use_formula and mode == "sum":
            if parts:
                f = "=" + "+".join(f"{L}{pr}" for pr in parts)
            else:
                a, b = sums[c.key]
                f = f"=SUM({L}{a}:{L}{b})"
            cell = ws.cell(r, p, f)
            _, fmt = cell_value(c, vals[c.key], spec)
        elif use_formula and mode == "row":
            refs = {k: f"{get_column_letter(colpos[k])}{r}" for k in formula_keys(c)}
            expr = c.formula.format(**refs)
            if c.round is not None:
                expr = f"ROUND({expr},{c.round})"
            cell = ws.cell(r, p, "=" + expr)
            _, fmt = cell_value(c, vals[c.key], spec)
        else:
            v, fmt = cell_value(c, vals[c.key], spec)
            cell = ws.cell(r, p, v)
        cell.font = BOLD
        if fmt:
            cell.number_format = fmt


# ------------------------------------------------------------ biểu mẫu hành chính
def write_form_header(ws, ds: Dataset, left: int, width: int) -> int:
    """Quốc hiệu, tên đơn vị, tên báo cáo. Trả về dòng tiếp theo còn trống."""
    right = left + width - 1
    half = left + width // 2 - 1
    merge_title(ws, 1, left, half, ds.org[0], bold=False)
    merge_title(ws, 1, half + 1, right, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
    merge_title(ws, 2, left, half, ds.org[1])
    merge_title(ws, 2, half + 1, right, "Độc lập - Tự do - Hạnh phúc")
    merge_title(ws, 4, left, right, ds.title)
    merge_title(ws, 5, left, right, f"Kỳ báo cáo: {ds.period}", bold=False)
    ws.cell(6, right, ds.unit_note).alignment = Alignment(horizontal="right")
    return 8


def write_form_footer(ws, row: int, left: int, width: int, rng) -> int:
    right = left + width - 1
    third = max(width // 3, 1)
    d = date(2025, 12, int(rng.integers(1, 29)))
    ws.cell(
        row + 1, right - 2, f"Hà Nội, ngày {d.day:02d} tháng {d.month:02d} năm {d.year}"
    )
    signers = ["Người lập biểu", "Kế toán trưởng", "Thủ trưởng đơn vị"]
    names = rng.choice(["Nguyễn Thu Hà", "Trần Văn Bình", "Lê Minh Tuấn", "Phạm Thị Lan",
                        "Đỗ Quang Huy", "Vũ Ngọc Anh"], size=3, replace=False)  # fmt: skip
    for k, s in enumerate(signers):
        c = left + k * third
        ws.cell(row + 2, c, s).font = BOLD
        ws.cell(row + 3, c, "(Ký, ghi rõ họ tên)")
        ws.cell(row + 7, c, str(names[k])).font = BOLD
    return row + 8


def write_notes(ws, row: int, left: int, rng) -> int:
    d = date(2025, 11, int(rng.integers(1, 29)))
    ws.cell(row + 1, left, f"Ghi chú: Số liệu được cập nhật đến ngày {fmt_vn_date(d)}.")
    ws.cell(
        row + 2,
        left,
        "(*) Các dòng để trống là chưa có số liệu; đề nghị các đơn vị rà soát lại.",
    )
    return row + 3


# ------------------------------------------------------------ sheet chính
def write_main_sheet(ws, ds: Dataset, spec: Spec, rng) -> list[dict]:
    multi_table = spec.has("multi_table")
    merged = spec.has("merged_rows") and not multi_table
    sections = spec.has("merged_data") and not multi_table
    cols = display_cols(
        ds, show_group=not (multi_table or sections), merged_group=merged
    )
    width = len(cols) + (1 if spec.has("noise") and len(cols) > 3 else 0)
    left, top = 1, 1
    span = width
    if multi_table and spec.orientation == "horizontal":
        span = width * len(ds.groups) + len(ds.groups) - 1
    if spec.has("offset"):
        left = int(rng.integers(2, 5))
    if spec.has("form"):
        top = write_form_header(ws, ds, left, span)
        if spec.has("offset"):
            top += int(rng.integers(1, 3))
    elif spec.has("offset"):
        top = int(rng.integers(2, 4))
        merge_title(ws, top, left, left + span - 1, ds.title)  # tiêu đề gộp phía trên
        top += 2
    kw = {
        "merged_group": merged, "totals": spec.has("totals"), "noise": spec.has("noise"),
        "header_levels": spec.header_levels, "sections": sections,
    }  # fmt: skip
    blocks = []
    if multi_table:
        gkey = ds.group_col.key
        for k, g in enumerate(ds.groups):
            part = ds.df[ds.df[gkey] == g]
            b = write_block(ws, ds, cols, part, spec, rng, top=top, left=left,
                            title=ds.group_title.format(g=g), grand=False, group_key=gkey, **kw)  # fmt: skip
            b["group"] = g
            blocks.append(b)
            if spec.orientation == "vertical":
                top = b["ref"][2] + 3
            else:
                left = b["ref"][3] + 2
        bottom = max(b["ref"][2] for b in blocks)
        right = max(b["ref"][3] for b in blocks)
        first_left = blocks[0]["ref"][1]
    else:
        b = write_block(
            ws, ds, cols, ds.df, spec, rng, top=top, left=left, grand=True, **kw
        )
        blocks.append(b)
        bottom, right, first_left = b["ref"][2], b["ref"][3], left
    if spec.has("side_note"):
        write_side_notes(ws, blocks[0], rng)
    if spec.has("noise"):
        bottom = write_notes(ws, bottom, first_left, rng)
    if spec.has("form"):
        write_form_footer(ws, bottom + 1, first_left, right - first_left + 1, rng)
    return blocks


def write_side_notes(ws, block: dict, rng) -> None:
    """Ghi chú đặt bên phải bảng, cùng dòng với bảng (cách 1 cột trống)."""
    col = block["ref"][3] + 2
    data_rows = sorted(block["rows"].values())
    picks = sorted(
        rng.choice(data_rows[1:], size=min(2, len(data_rows) - 1), replace=False)
    )
    rows = [block["header_rows"][0], *(int(r) for r in picks)]
    notes = [
        SIDE_NOTES[0],
        *rng.choice(SIDE_NOTES[1:], size=len(rows) - 1, replace=False),
    ]
    block["side_notes"] = []
    for r, text in zip(rows, notes, strict=True):
        ws.cell(r, col, str(text)).font = Font(italic=True)
        block["side_notes"].append({"row": r, "col": col, "text": str(text)})


def altered_copy(ds: Dataset, rng) -> pd.DataFrame:
    """Bản số liệu cũ: ~60% dòng có số liệu gốc lệch 5–20% (dùng cho sheet ẩn mâu thuẫn)."""
    old = ds.df.copy()
    pick = rng.random(len(old)) < 0.6
    for c in ds.cols:
        if c.role != "value" or not c.numeric or c.formula:
            continue
        sign = rng.choice([-1.0, 1.0], size=len(old))
        factor = np.where(pick, 1 + sign * rng.uniform(0.05, 0.2, len(old)), 1.0)
        vals = old[c.key].astype(float).to_numpy() * factor
        if c.kind == "money":
            old[c.key] = [round(v / 1000) * 1000 for v in vals]
        elif c.kind == "int":
            old[c.key] = [round(v) for v in vals]
        else:
            old[c.key] = [round_half_up(min(max(v, 0), 10), 1) for v in vals]
    return apply_formulas(old, ds.cols)


def autosize(ws) -> None:
    widths: dict[int, int] = {}
    merged = {(r, c) for m in ws.merged_cells.ranges if m.max_col > m.min_col
              for r in range(m.min_row, m.max_row + 1) for c in range(m.min_col, m.max_col + 1)}  # fmt: skip
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None or (cell.row, cell.column) in merged:
                continue
            n = len(str(cell.value)) if not isinstance(cell.value, datetime) else 10
            if isinstance(cell.value, (int, float)):
                n = len(f"{cell.value:,.2f}")
            widths[cell.column] = max(widths.get(cell.column, 0), min(n, 45))
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = max(8, w + 2)


def build_xlsx(path, ds: Dataset, spec: Spec, rng, sheet_name: str) -> dict:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    blocks = write_main_sheet(ws, ds, spec, rng)
    autosize(ws)
    aux_block = None
    if spec.has("multi_sheet"):
        aux = ds.aux
        ws2 = wb.create_sheet(aux.sheet)
        aux_block = write_block(ws2, ds, aux.cols, aux.df, Spec(features=("simple",)), rng,
                                top=1, left=1, group_key=aux.cols[0].key, table="aux")  # fmt: skip
        autosize(ws2)
        ws3 = wb.create_sheet("DanhMuc")
        ws3.cell(1, 1, f"Danh mục {ds.group_label}").font = BOLD
        for k, g in enumerate(ds.groups):
            ws3.cell(k + 2, 1, g)
        cat = next((c for c in ds.cols if c.role == "category"), None)
        if cat is not None:
            ws3.cell(1, 2, f"Danh mục {cat.natural}").font = BOLD
            for k, v in enumerate(sorted(ds.df[cat.key].unique())):
                ws3.cell(k + 2, 2, v)
        ws3.sheet_state = "hidden"
    hidden_sheet = None
    if spec.has("hidden_conflict"):
        hidden_sheet = f"{sheet_name} (bản cũ)"
        ws4 = wb.create_sheet(hidden_sheet)
        ws4.cell(1, 1, ds.title).font = BOLD
        write_block(ws4, ds, display_cols(ds, True, False), altered_copy(ds, rng),
                    Spec(features=("simple",), formulas=False), rng, top=3, left=1,
                    table="old")  # fmt: skip
        autosize(ws4)
        ws4.sheet_state = "hidden"
    wb.properties.creator = "ExcelMind eval generator"
    wb.properties.created = FIXED_TIME
    wb.properties.modified = FIXED_TIME
    wb.save(path)
    return {
        "blocks": blocks,
        "aux_block": aux_block,
        "sheets": wb.sheetnames,
        "hidden_sheet": hidden_sheet,
    }


# ------------------------------------------------------------ CSV
def build_csv(path, ds: Dataset, spec: Spec, rng) -> dict:
    cols = display_cols(ds, show_group=True, merged_group=False)
    layout: list[Col | None] = list(cols)
    noise = spec.has("noise")
    if noise:
        layout.insert(2, None)
    pad = int(rng.integers(1, 3)) if spec.has("offset") else 0
    lines: list[list[str]] = []

    def add(fields: list[str]) -> int:
        lines.append([""] * pad + fields if fields else [])
        return len(lines)

    if spec.has("form"):
        add([ds.org[1]])
        add(["CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"])
        add(["Độc lập - Tự do - Hạnh phúc"])
        add([])
    if spec.has("offset") or spec.has("form"):
        add([ds.title])
        add([ds.unit_note])
        add([])
    add([c.flat if c else "" for c in layout])
    colpos = {c.key: k + 1 + pad for k, c in enumerate(layout) if c is not None}
    block = {"table": "main", "sheet": None, "cols": colpos, "rows": {}, "totals": []}
    gkey = ds.group_col.key
    blank_rows = set()
    if noise:
        cand = list(ds.df.index[:-1])
        blank_rows = set(
            rng.choice(cand, size=min(3, len(cand)), replace=False).tolist()
        )
    for g in ds.groups:
        sub = ds.df[ds.df[gkey] == g]
        for idx, row in sub.iterrows():
            fields = [text_value(c, row[c.key], spec) if c else "" for c in layout]
            block["rows"][int(idx)] = add(fields)
            if idx in blank_rows:
                add([])
        if spec.has("totals"):
            vals = total_values(cols, sub)
            label = f"Cộng {ds.gp(g)}"
            fields = [
                text_value(c, vals[c.key], spec) if c and c.key in vals else ""
                for c in layout
            ]
            fields[0] = label
            block["totals"].append({"row": add(fields), "label": label, "values": vals})
    if spec.has("totals"):
        vals = total_values(cols, ds.df)
        fields = [
            text_value(c, vals[c.key], spec) if c and c.key in vals else ""
            for c in layout
        ]
        fields[0] = "Tổng cộng"
        block["totals"].append(
            {"row": add(fields), "label": "Tổng cộng", "values": vals}
        )
    if noise:
        add([])
        add(
            [
                f"Ghi chú: Số liệu được cập nhật đến ngày {fmt_vn_date(date(2025, 11, 28))}."
            ]
        )
    if spec.has("form"):
        add([])
        add(["Người lập biểu", "", "", "Thủ trưởng đơn vị"])
        add(["Nguyễn Thu Hà", "", "", "Trần Văn Bình"])
    delim = ";" if spec.encoding == "cp1258" else ","
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=delim, lineterminator="\r\n")
    for ln in lines:
        writer.writerow(ln)
    text = buf.getvalue()
    data = (
        encode_cp1258(text) if spec.encoding == "cp1258" else text.encode("utf-8-sig")
    )
    with open(path, "wb") as f:
        f.write(data)
    block["ref"] = [1, 1, len(lines), len(layout) + pad]
    return {"blocks": [block], "aux_block": None, "sheets": [], "encoding": spec.encoding,
            "delimiter": delim}  # fmt: skip
