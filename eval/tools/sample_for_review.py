"""In ngẫu nhiên N câu hỏi kèm sheet và vùng ô liên quan để kiểm tra tay.

Chạy (trong core/):
    uv run --group eval python ../eval/tools/sample_for_review.py [-n 20] [--seed S]
        [--split dev|test] [--category lookup] [--file 03_doanh_thu.xlsx]

Giá trị in ra đọc TRỰC TIẾP từ file Excel/CSV (không phải từ dữ liệu gốc) để đối chiếu
với đáp án. Câu source: real chỉ in câu hỏi và đáp án (không có vùng ô).
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import random
import sys
from pathlib import Path

import yaml
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "generator"))

from common import decode_cp1258
from schema import FILES_DIR, QUESTIONS_PATH, TRUTH_DIR
from verify import XlsBook, XlsxBook

MAX_ROWS = 8


class FileView:
    """Đọc giá trị ô của một file (xlsx/xls: giá trị cache, ô gộp lấy ô gốc; csv: chuỗi)."""

    def __init__(self, path: Path, truth: dict):
        self.csv_rows = None
        self.wb = None
        if path.suffix == ".csv":
            raw = path.read_bytes()
            pl = truth["placement"]
            text = (
                decode_cp1258(raw)
                if pl["encoding"] == "cp1258"
                else raw.decode("utf-8-sig")
            )
            self.csv_rows = list(
                csv.reader(io.StringIO(text, newline=""), delimiter=pl["delimiter"])
            )
        else:
            self.wb = XlsBook(path) if path.suffix == ".xls" else XlsxBook(path)

    def get(self, sheet: str | None, r: int, c: int):
        if self.csv_rows is not None:
            line = self.csv_rows[r - 1] if r - 1 < len(self.csv_rows) else []
            return line[c - 1] if c - 1 < len(line) else ""
        return self.wb.read(sheet, r, c)[0]


def compress(rows: list[int]) -> list[tuple[int, int]]:
    out: list[tuple[int, int]] = []
    for r in sorted(rows):
        if out and r <= out[-1][1] + 2:  # cho phép dòng trống/dòng cộng xen giữa
            out[-1] = (out[-1][0], r)
        else:
            out.append((r, r))
    return out


def resolve_rows(ev_rows, truth: dict, data: dict, gkey: str) -> list[str]:
    if ev_rows == "all":
        return list(data)
    if isinstance(ev_rows, dict):
        return [k for k, row in data.items() if row[gkey] == ev_rows["group"]]
    return [str(i) for i in ev_rows]


def show_block(
    view: FileView,
    block: dict,
    idxs: list[str],
    cols: list[str],
    names: dict,
    ind="    ",
):
    rows = [block["rows"][i] for i in idxs if i in block["rows"]]
    if not rows:
        return
    sheet = block["sheet"]
    prefix = f"{sheet}!" if sheet else ""
    present = [c for c in cols if c in block["cols"]]
    refs = []
    for c in present:
        L = get_column_letter(block["cols"][c])
        for a, b in compress(rows):
            refs.append(f"{L}{a}" if a == b else f"{L}{a}:{L}{b}")
    where = "CSV dòng/cột" if sheet is None else "Vùng ô"
    print(f"{ind}{where}: {prefix}{', '.join(refs)}")
    header = " | ".join(names.get(c, c) for c in present)
    print(f"{ind}  dòng | {header}")
    for r in sorted(rows)[:MAX_ROWS]:
        vals = " | ".join(str(view.get(sheet, r, block["cols"][c])) for c in present)
        print(f"{ind}  {r:>4} | {vals}")
    if len(rows) > MAX_ROWS:
        print(f"{ind}  ... (+{len(rows) - MAX_ROWS} dòng)")
    for t in block["totals"]:
        if any(a <= t["row"] <= b + 1 for a, b in compress(rows)):
            vals = " | ".join(
                str(view.get(sheet, t["row"], block["cols"][c])) for c in present
            )
            print(
                f"{ind}  {t['row']:>4} | {vals}   <- dòng cộng '{t['label']}' (không tính vào đáp án)"
            )


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("-n", type=int, default=20)
    ap.add_argument(
        "--seed", type=int, default=None, help="mặc định ngẫu nhiên mỗi lần chạy"
    )
    ap.add_argument("--split")
    ap.add_argument("--category")
    ap.add_argument("--file")
    args = ap.parse_args()
    data = yaml.safe_load(QUESTIONS_PATH.read_text(encoding="utf-8"))
    pool = [
        q
        for q in data
        if (not args.split or q["split"] == args.split)
        and (not args.category or q["category"] == args.category)
        and (not args.file or q["file"] == args.file)
    ]
    seed = args.seed if args.seed is not None else random.randrange(10**6)
    picks = random.Random(seed).sample(pool, min(args.n, len(pool)))
    print(
        f"In {len(picks)}/{len(pool)} câu (seed={seed}; chạy lại với --seed {seed} để xem lại)\n"
    )
    views: dict[str, FileView] = {}
    for k, q in enumerate(picks, 1):
        sheet = q["sheet"] if q["sheet"] is not None else "(CSV)"
        print(f"[{k}] {q['id']}  ({q['category']}, {q['split']}, {q['source']})")
        print(f"    File: {q['file']}  Sheet: {sheet}  Bố cục: {';'.join(q['layout'])}")
        print(f"    Hỏi:  {q['question']}")
        tol = f"  (sai số ±{q['tolerance']})" if q.get("tolerance") else ""
        print(f"    Đáp:  {q['answer']}  [{q['answer_type']}]{tol}")
        tp = TRUTH_DIR / f"{Path(q['file']).stem}.json"
        if q["source"] != "synthetic" or not tp.exists():
            print()
            continue
        truth = json.loads(tp.read_text(encoding="utf-8"))
        ev = truth["evidence"].get(q["id"])
        if q["file"] not in views:
            views[q["file"]] = FileView(FILES_DIR / q["file"], truth)
        view = views[q["file"]]
        names = {c["key"]: c["flat"] for c in truth["columns"]}
        idxs = resolve_rows(ev["rows"], truth, truth["data"], truth["group"])
        cols = list(dict.fromkeys([truth["key"], truth["group"], *ev["cols"]]))
        for block in truth["placement"]["blocks"]:
            show_block(view, block, idxs, cols, names)
        if ev.get("aux_groups") and truth["placement"].get("aux_block"):
            aux = truth["aux"]
            akey = aux["columns"][0]["key"]
            aidx = [
                k for k, row in aux["data"].items() if row[akey] in ev["aux_groups"]
            ]
            anames = {c["key"]: c["flat"] for c in aux["columns"]}
            print("    Sheet phụ:")
            show_block(
                view, truth["placement"]["aux_block"], aidx, list(anames), anames
            )
        print()
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
