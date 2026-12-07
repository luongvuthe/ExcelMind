"""Tự kiểm tra: đọc lại từng file đã sinh, so giá trị trong ô với dữ liệu gốc (truth/).

Chạy (trong core/):  uv run --group eval python ../eval/generator/verify.py [tên file ...]
xlsx đọc bằng openpyxl data_only=True (giá trị cache do Excel tính); CSV giải mã theo đúng
mã hóa. Ô công thức chưa có cache chỉ được chấp nhận khi file có nhãn formula_no_cache.
"""

from __future__ import annotations

import csv
import io
import json
import sys
from datetime import date, datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import xlrd
from common import decode_cp1258
from domains import Col
from layouts import Spec, text_value
from openpyxl import load_workbook
from schema import FILES_DIR, TRUTH_DIR

MAX_REPORT = 5


def make_cols(meta: list[dict]) -> dict[str, Col]:
    return {
        m["key"]: Col(
            m["key"],
            m["flat"],
            m.get("natural", ""),
            m["kind"],
            decimals=m.get("decimals", 0),
        )
        for m in meta
    }


def to_value(col: Col, raw):
    """Giá trị trong truth JSON -> kiểu Python (ngày ISO -> date)."""
    if raw is None:
        return None
    if col.kind == "date":
        return date.fromisoformat(raw)
    return raw


class Checker:
    def __init__(self, truth: dict):
        self.truth = truth
        self.errors: list[str] = []
        self.no_cache = 0
        self.checked = 0
        sp = truth["spec"]
        self.spec = Spec(
            features=tuple(truth["layout"]), header_levels=sp["header_levels"],
            orientation=sp["orientation"], money_suffix=sp["money_suffix"],
            encoding=sp["encoding"], formulas=sp["formulas"], total_formulas=sp["total_formulas"],
        )  # fmt: skip

    def compare(
        self, where: str, col: Col, expected, actual, as_text: bool, is_formula=False
    ):
        self.checked += 1
        if expected is None:
            if actual not in (None, ""):
                self.errors.append(f"{where}: mong đợi ô trống, thấy {actual!r}")
            return
        if actual is None and is_formula and "formula_no_cache" in self.truth["layout"]:
            self.no_cache += 1
            return
        if as_text or col.kind in ("text", "code"):
            exp = text_value(col, expected, self.spec) if as_text else str(expected)
            if str(actual if actual is not None else "") != exp:
                self.errors.append(
                    f"{where} [{col.key}]: mong đợi {exp!r}, thấy {actual!r}"
                )
            return
        if col.kind == "date":
            ok = isinstance(actual, datetime) and actual.date() == expected
        else:
            ok = isinstance(actual, (int, float)) and abs(
                actual - expected
            ) <= 1e-9 * max(1, abs(expected))
        if not ok:
            self.errors.append(
                f"{where} [{col.key}]: mong đợi {expected!r}, thấy {actual!r}"
            )


class XlsxBook:
    """Đọc xlsx: giá trị cache (data_only) + biết ô nào là công thức."""

    def __init__(self, path: Path):
        self.wb_v = load_workbook(path, data_only=True)
        self.wb_f = load_workbook(path, data_only=False)
        self.merged = {}
        for ws in self.wb_v.worksheets:
            m = {}
            for rng in ws.merged_cells.ranges:
                for r in range(rng.min_row, rng.max_row + 1):
                    for c in range(rng.min_col, rng.max_col + 1):
                        m[(r, c)] = (rng.min_row, rng.min_col)
            self.merged[ws.title] = m

    def read(self, sheet: str, r: int, c: int):
        r0, c0 = self.merged[sheet].get((r, c), (r, c))
        f = self.wb_f[sheet].cell(r0, c0).value
        return self.wb_v[sheet].cell(r0, c0).value, isinstance(f, str) and f.startswith(
            "="
        )

    def hidden(self) -> list[str]:
        return [ws.title for ws in self.wb_v.worksheets if ws.sheet_state != "visible"]


class XlsBook:
    """Đọc .xls bằng xlrd (chỉ số 0); ngày đổi sang datetime, ô trống thành None."""

    def __init__(self, path: Path):
        self.book = xlrd.open_workbook(str(path), formatting_info=True)
        self.merged = {}
        for sh in self.book.sheets():
            m = {}
            for rlo, rhi, clo, chi in sh.merged_cells:
                for r in range(rlo, rhi):
                    for c in range(clo, chi):
                        m[(r + 1, c + 1)] = (rlo + 1, clo + 1)
            self.merged[sh.name] = m

    def read(self, sheet: str, r: int, c: int):
        r0, c0 = self.merged[sheet].get((r, c), (r, c))
        sh = self.book.sheet_by_name(sheet)
        if r0 > sh.nrows or c0 > sh.ncols:
            return None, False
        cell = sh.cell(r0 - 1, c0 - 1)
        if cell.ctype == xlrd.XL_CELL_EMPTY or cell.ctype == xlrd.XL_CELL_BLANK:
            return None, False
        if cell.ctype == xlrd.XL_CELL_DATE:
            return xlrd.xldate_as_datetime(cell.value, self.book.datemode), False
        return cell.value, False

    def hidden(self) -> list[str]:
        return [sh.name for sh in self.book.sheets() if sh.visibility != 0]


def check_book(path: Path, truth: dict) -> Checker:
    ck = Checker(truth)
    book = XlsBook(path) if path.suffix == ".xls" else XlsxBook(path)
    vn = ck.spec.vn
    pl = truth["placement"]
    blocks = [(b, truth["columns"], truth["data"]) for b in pl["blocks"]]
    if pl.get("aux_block"):
        aux = truth["aux"]
        blocks.append((pl["aux_block"], aux["columns"], aux["data"]))
    for block, meta, data in blocks:
        cols = make_cols(meta)
        sheet = block["sheet"]
        for idx, r in block["rows"].items():
            row = data[str(idx)]
            for key, c in block["cols"].items():
                col = cols[key]
                val, is_f = book.read(sheet, r, c)
                ck.compare(f"{sheet}!R{r}C{c}", col, to_value(col, row[key]), val,
                           as_text=vn and block["table"] == "main", is_formula=is_f)  # fmt: skip
        for t in block["totals"]:
            for key, v in t["values"].items():
                val, is_f = book.read(sheet, t["row"], block["cols"][key])
                ck.compare(f"{sheet}!R{t['row']} ({t['label']})", cols[key], v, val,
                           as_text=vn, is_formula=is_f)  # fmt: skip
        # dòng nhóm gộp ngang (merged_data) và ghi chú cạnh bảng (side_note)
        for sec in block.get("sections", []):
            val, _ = book.read(sheet, sec["row"], block["ref"][1])
            if val != sec["label"]:
                ck.errors.append(
                    f"{sheet}!R{sec['row']}: dòng nhóm mong đợi {sec['label']!r}, thấy {val!r}"
                )
        for note in block.get("side_notes", []):
            val, _ = book.read(sheet, note["row"], note["col"])
            if val != note["text"]:
                ck.errors.append(
                    f"{sheet}!R{note['row']}C{note['col']}: ghi chú mong đợi {note['text']!r}, thấy {val!r}"
                )
    hidden = book.hidden()
    if "multi_sheet" in truth["layout"] and not hidden:
        ck.errors.append("multi_sheet nhưng không có sheet ẩn")
    if pl.get("hidden_sheet") and pl["hidden_sheet"] not in hidden:
        ck.errors.append(f"hidden_conflict: sheet {pl['hidden_sheet']!r} không bị ẩn")
    return ck


def check_csv(path: Path, truth: dict) -> Checker:
    ck = Checker(truth)
    pl = truth["placement"]
    raw = path.read_bytes()
    text = decode_cp1258(raw) if pl["encoding"] == "cp1258" else raw.decode("utf-8-sig")
    if pl["encoding"] == "utf-8-sig" and not raw.startswith(b"\xef\xbb\xbf"):
        ck.errors.append("thiếu BOM UTF-8")
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=pl["delimiter"]))
    cols = make_cols(truth["columns"])

    def cell(r, c):
        line = rows[r - 1] if r - 1 < len(rows) else []
        return line[c - 1] if c - 1 < len(line) else ""

    for block in pl["blocks"]:
        for idx, r in block["rows"].items():
            row = truth["data"][str(idx)]
            for key, c in block["cols"].items():
                col = cols[key]
                ck.compare(
                    f"dòng {r} cột {c}",
                    col,
                    to_value(col, row[key]),
                    cell(r, c),
                    as_text=True,
                )
        for t in block["totals"]:
            for key, v in t["values"].items():
                ck.compare(f"dòng {t['row']} ({t['label']})", cols[key], v, cell(t["row"], block["cols"][key]),
                           as_text=True)  # fmt: skip
    return ck


def main(argv: list[str]) -> int:
    names = set(argv)
    bad = 0
    total_cells = 0
    for tp in sorted(TRUTH_DIR.glob("*.json")):
        truth = json.loads(tp.read_text(encoding="utf-8"))
        if names and truth["file"] not in names:
            continue
        path = FILES_DIR / truth["file"]
        if not path.exists():
            print(f"[LỖI] {truth['file']}: không tìm thấy file")
            bad += 1
            continue
        ck = (
            check_csv(path, truth) if path.suffix == ".csv" else check_book(path, truth)
        )
        total_cells += ck.checked
        if ck.errors:
            bad += 1
            print(f"[LỆCH] {truth['file']}: {len(ck.errors)} ô")
            for e in ck.errors[:MAX_REPORT]:
                print(f"        {e}")
        elif ck.no_cache:
            print(
                f"[OK*] {truth['file']}: {ck.no_cache} ô công thức chưa có cache (formula_no_cache)"
            )
    print(f"Tự kiểm tra: {total_cells} ô đã so sánh, {bad} file lệch.")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main(sys.argv[1:]))
