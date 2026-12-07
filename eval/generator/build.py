"""Sinh bộ dữ liệu đánh giá tổng hợp (P7a).

Chạy (trong core/):
    uv run --group eval python ../eval/generator/build.py [--no-excel] [--skip-verify]

Kết quả: eval/dataset/files/, questions.yaml, manifest.csv, truth/ (đáp án gốc + vị trí ô).
Seed cố định: chạy lại cho cùng dữ liệu, cùng câu hỏi, cùng đáp án.
"""

from __future__ import annotations

import argparse
import csv
import json
import sys
from collections import Counter
from datetime import date
from pathlib import Path

import numpy as np
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))

from common import to_py
from domains import LARGE_OK, MAKERS, MAX_GROUPS, TOTALS_OK
from excel_recalc import excel_available, recalc_with_excel, save_as_xls
from layouts import Spec, build_csv, build_xlsx
from questions import QuestionGenerator
from schema import (
    DATASET_DIR,
    FIELDS,
    FILES_DIR,
    MANIFEST_PATH,
    QUESTIONS_PATH,
    TRUTH_DIR,
)

BASE_SEED = 20261201
DEV_RATIO = 0.3
BASE_CATEGORIES = ["lookup", "aggregate", "count", "compare", "filter"]
CROSS_PER_FILE = 3  # số câu cross_sheet mỗi file multi_sheet

# Mỗi dòng: (đặc điểm bố cục, tùy chọn). ~60 file, mỗi đặc điểm xuất hiện 8–12 lần.
PLAN: list[tuple[tuple[str, ...], dict]] = [
    (("simple",), {}), (("simple",), {}), (("simple",), {}), (("simple",), {}), (("simple",), {}),
    (("offset",), {}), (("offset", "form"), {}), (("offset", "totals"), {}),
    (("offset", "noise"), {}), (("offset", "multi_header"), {}), (("offset", "vn_formats"), {}),
    (("merged_rows",), {}), (("merged_rows", "totals"), {}), (("merged_rows", "multi_header"), {}),
    (("merged_rows", "form", "totals"), {}), (("merged_rows", "noise"), {}),
    (("merged_rows", "vn_formats"), {}), (("merged_rows", "offset", "multi_header", "totals"), {}),
    (("multi_header",), {}), (("multi_header", "totals"), {}), (("multi_header", "vn_formats"), {}),
    (("multi_header", "noise"), {}), (("multi_header", "large"), {}),
    (("multi_table",), {"orientation": "vertical"}), (("multi_table",), {"orientation": "horizontal"}),
    (("multi_table", "totals"), {"orientation": "vertical"}),
    (("multi_table", "form"), {"orientation": "vertical"}),
    (("multi_table", "noise"), {"orientation": "horizontal"}),
    (("multi_table", "multi_header"), {"orientation": "vertical"}),
    (("multi_table", "vn_formats"), {"orientation": "horizontal"}),
    (("form",), {}), (("form", "vn_formats"), {}), (("form", "noise"), {}),
    (("form", "multi_header"), {}),
    (("totals",), {}), (("totals", "vn_formats"), {}), (("totals", "noise"), {}),
    (("totals", "large"), {}),
    (("vn_formats",), {}), (("vn_formats", "noise"), {}), (("vn_formats", "large"), {}),
    (("multi_sheet",), {}), (("multi_sheet", "large"), {}), (("multi_sheet", "totals"), {}),
    (("multi_sheet", "merged_rows"), {}), (("multi_sheet", "multi_header"), {}),
    (("multi_sheet", "form"), {}), (("multi_sheet", "multi_table"), {"orientation": "vertical"}),
    (("multi_sheet", "vn_formats", "noise"), {}),
    (("noise",), {}), (("noise", "large"), {}), (("large",), {}),
    (("csv",), {"encoding": "utf-8-sig"}),
    (("csv", "vn_formats"), {"encoding": "utf-8-sig"}),
    (("csv", "vn_formats"), {"encoding": "cp1258"}),
    (("csv", "large"), {"encoding": "utf-8-sig"}),
    (("csv", "noise"), {"encoding": "utf-8-sig"}),
    (("csv", "totals", "vn_formats"), {"encoding": "cp1258"}),
    (("csv", "offset", "form"), {"encoding": "utf-8-sig"}),
    (("csv", "vn_formats", "noise", "large"), {"encoding": "cp1258"}),
    # --- P7a bổ sung: luôn THÊM VÀO CUỐI để 60 file đầu không đổi (seed, tên file, split)
    (("side_note",), {}), (("side_note", "offset"), {}),
    (("merged_data",), {}), (("merged_data", "totals"), {}),
    (("xls",), {}), (("xls", "merged_rows", "totals"), {}),
    (("hidden_conflict",), {}), (("hidden_conflict", "totals"), {}),
]  # fmt: skip
# Split được chia theo từng đợt file để thêm file mới không làm đổi split của file cũ.
# Đợt bổ sung dùng tỉ lệ 0,5 để mỗi cặp đặc điểm mới có đúng 1 file trong dev.
SPLIT_BATCHES = [(0, 60, DEV_RATIO), (60, 68, 0.5)]


def assign_domains() -> list[str]:
    """Chọn lĩnh vực cho từng file: thỏa ràng buộc, cân bằng số file mỗi lĩnh vực."""
    used: Counter = Counter()
    order = list(MAKERS)
    out = []
    for i, (feats, _) in enumerate(PLAN):
        allowed = list(order)
        if "large" in feats:
            allowed = [d for d in allowed if d in LARGE_OK]
        if "totals" in feats:
            allowed = [d for d in allowed if d in TOTALS_OK]
        rot = allowed[i % len(allowed) :] + allowed[: i % len(allowed)]
        d = min(rot, key=lambda x: used[x])
        used[d] += 1
        out.append(d)
    return out


def assign_splits() -> list[str]:
    """Split theo FILE, phân tầng theo đặc điểm bố cục chính (đặc điểm đầu tiên)."""
    splits = ["test"] * len(PLAN)
    for k, (start, end, ratio) in enumerate(SPLIT_BATCHES):
        rng = np.random.default_rng(BASE_SEED + 1_000_000 * k)
        groups: dict[str, list[int]] = {}
        for i in range(start, end):
            groups.setdefault(PLAN[i][0][0], []).append(i)
        ordered: list[int] = []
        for idx in groups.values():
            ordered += [idx[j] for j in rng.permutation(len(idx))]
        offset = float(rng.random())
        for pos, i in enumerate(ordered):
            if int((pos + 1) * ratio + offset) - int(pos * ratio + offset) == 1:
                splits[i] = "dev"
    assert SPLIT_BATCHES[-1][1] == len(PLAN), (
        "PLAN mới thêm file: cập nhật SPLIT_BATCHES"
    )
    return splits


def pick_categories(rng, n_q: int, multi_sheet: bool, used: Counter) -> list[str]:
    cats = []
    if multi_sheet:
        cats += ["cross_sheet"] * CROSS_PER_FILE
    base = list(BASE_CATEGORIES)
    rng.shuffle(base)
    base.sort(key=lambda c: used[c])
    while len(cats) < n_q:
        cats.append(base[(len(cats)) % len(base)])
    return cats


def jsonable(v):
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and np.isnan(v):
        return None
    return to_py(v)


def build(no_excel: bool, limit: int | None) -> list[dict]:
    FILES_DIR.mkdir(parents=True, exist_ok=True)
    TRUTH_DIR.mkdir(parents=True, exist_ok=True)
    for p in list(FILES_DIR.iterdir()) + list(TRUTH_DIR.iterdir()):
        if p.is_file():
            p.unlink()  # chỉ xóa file do bộ sinh tạo; thư mục files/real/ được giữ
    use_excel = not no_excel and excel_available()
    print(f"Microsoft Excel: {'có, tính lại công thức' if use_excel else 'KHÔNG dùng'}")

    domains = assign_domains()
    n_files = len(PLAN) if limit is None else limit
    splits = assign_splits()
    used_cats: Counter = Counter()
    records = []
    for i in range(n_files):
        feats, opts = PLAN[i]
        domain = domains[i]
        seed = BASE_SEED + i
        rng = np.random.default_rng(seed)
        large = "large" in feats
        multi_table = "multi_table" in feats
        if large:
            hi = 2000
            n_rows = int(rng.integers(500, hi + 1))
            n_groups = int(rng.integers(5, MAX_GROUPS[domain] + 1))
        else:
            n_rows = int(rng.integers(10, 31))
            n_groups = (
                int(rng.integers(2, 4)) if multi_table else int(rng.integers(3, 5))
            )
        n_groups = min(n_groups, MAX_GROUPS[domain])
        ds = MAKERS[domain](rng, n_rows, n_groups)
        is_csv = "csv" in feats
        spec = Spec(
            features=feats,
            header_levels=int(rng.choice([2, 3])) if "multi_header" in feats else 1,
            orientation=opts.get("orientation", "vertical"),
            money_suffix=bool(rng.random() < 0.5),
            encoding=opts.get("encoding", "utf-8-sig"),
            formulas=not is_csv and "vn_formats" not in feats,
            total_formulas=use_excel,
        )
        to_xls = "xls" in feats and use_excel
        if "xls" in feats and not use_excel:
            print(
                f"  [CẢNH BÁO] file {i + 1:02d}: không có Excel để lưu .xls, giữ .xlsx"
            )
            feats = tuple(f for f in feats if f != "xls") or ("simple",)
            spec.features = feats
        ext = "csv" if is_csv else ("xls" if to_xls else "xlsx")
        name = f"{i + 1:02d}_{ds.slug}.{ext}"
        path = FILES_DIR / name
        build_path = path.with_suffix(".xlsx") if to_xls else path
        if is_csv:
            placement = build_csv(path, ds, spec, rng)
            sheet = None
        else:
            sheet = (
                ds.sheet
                if "multi_sheet" in feats
                else str(rng.choice([ds.sheet, "Sheet1"]))
            )
            placement = build_xlsx(build_path, ds, spec, rng, sheet)
        layout = list(feats)
        if spec.formulas and not use_excel:
            layout.append("formula_no_cache")

        qg = QuestionGenerator(ds, rng, with_aux="multi_sheet" in feats)
        n_q = int(rng.integers(4, 7))
        multi_sheet = "multi_sheet" in feats
        if multi_sheet:
            n_q = max(n_q, CROSS_PER_FILE + 2)
        # file vn_formats/csv: câu đầu bắt buộc hỏi vào cột %, ngày hoặc tiền (kiểm tra chuẩn hóa)
        focus = "vn_formats" in feats or is_csv
        plan = ["focus"] if focus else []
        plan += pick_categories(rng, n_q - len(plan), multi_sheet, used_cats)
        questions = []
        seen = set()
        for cat in plan:
            for _ in range(10):
                q = qg.make_focus() if cat == "focus" else qg.make(cat)
                if q and q["question"] not in seen:
                    break
            if not q or q["question"] in seen:
                continue
            seen.add(q["question"])
            cat = q["category"]
            used_cats[cat] += 1
            qid = f"{Path(name).stem}-q{len(questions) + 1}"
            q_sheet = sheet
            if cat == "cross_sheet":
                q_sheet = [sheet, ds.aux.sheet]
            questions.append({"id": qid, "sheet": q_sheet, **q})

        truth = {
            "file": name,
            "domain": domain,
            "layout": layout,
            "seed": seed,
            "split": splits[i],
            "spec": {k: getattr(spec, k) for k in ("header_levels", "orientation", "money_suffix",
                                                   "encoding", "formulas", "total_formulas")},
            "columns": [{"key": c.key, "flat": c.flat, "natural": c.natural, "kind": c.kind,
                         "role": c.role, "formula": c.formula, "decimals": c.decimals}
                        for c in ds.cols],
            "key": ds.key_col.key,
            "group": ds.group_col.key,
            "data": {str(k): {c: jsonable(v) for c, v in row.items()}
                     for k, row in ds.df.to_dict("index").items()},
            "aux": {"sheet": ds.aux.sheet,
                    "columns": [{"key": c.key, "flat": c.flat, "kind": c.kind,
                                 "decimals": c.decimals} for c in ds.aux.cols],
                    "data": {str(k): {c: jsonable(v) for c, v in row.items()}
                             for k, row in ds.aux.df.to_dict("index").items()}},
            "placement": placement,
            "evidence": {q["id"]: q["evidence"] for q in questions},
        }  # fmt: skip
        (TRUTH_DIR / f"{Path(name).stem}.json").write_text(
            json.dumps(truth, ensure_ascii=False, indent=1, default=jsonable),
            encoding="utf-8",
        )
        records.append(
            {
                "file": name,
                "domain": ds.domain_vn,
                "layout": layout,
                "n_rows": len(ds.df),
                "seed": seed,
                "split": splits[i],
                "details": details(spec, sheet, placement),
                "questions": questions,
                "path": path,
                "build_path": build_path,
                "has_formula": spec.formulas,
            }
        )
        print(f"  {name:28s} {domain:9s} {len(ds.df):5d} dòng  {';'.join(layout)}")

    if use_excel:
        targets = [
            r["path"]
            for r in records
            if r["has_formula"] and r["path"].suffix == ".xlsx"
        ]
        print(f"Tính lại công thức bằng Excel cho {len(targets)} file...")
        recalc_with_excel(targets)
        conv = [
            (r["build_path"], r["path"]) for r in records if r["path"].suffix == ".xls"
        ]
        if conv:
            print(f"Lưu {len(conv)} file sang .xls bằng Excel...")
            save_as_xls(conv)
    return records


def details(spec: Spec, sheet, placement) -> str:
    parts = []
    if spec.header_levels > 1:
        parts.append(f"header_levels={spec.header_levels}")
    if spec.has("multi_table"):
        parts.append(f"tables={len(placement['blocks'])}/{spec.orientation}")
    if spec.has("csv"):
        parts.append(f"encoding={spec.encoding}")
    if placement.get("hidden_sheet"):
        parts.append(f"hidden={placement['hidden_sheet']}")
    if spec.vn and spec.money_suffix:
        parts.append("money_suffix")
    if sheet:
        parts.append(f"sheets={'|'.join(placement['sheets'])}")
    return "; ".join(parts)


def write_outputs(records: list[dict]) -> None:
    real = []
    if QUESTIONS_PATH.exists():
        old = yaml.safe_load(QUESTIONS_PATH.read_text(encoding="utf-8")) or []
        real = [q for q in old if q.get("source") == "real"]
    out = []
    for r in records:
        for q in r["questions"]:
            item = {
                "id": q["id"],
                "file": r["file"],
                "sheet": q["sheet"],
                "question": q["question"],
                "answer": q["answer"],
                "answer_type": q["answer_type"],
                "tolerance": q["tolerance"],
                "category": q["category"],
                "layout": r["layout"],
                "split": r["split"],
                "source": "synthetic",
                "verified": True,
            }
            out.append({k: item[k] for k in FIELDS})
    header = (
        "# Bộ câu hỏi đánh giá ExcelMind (P7a). Câu synthetic do eval/generator/build.py sinh,\n"
        "# đáp án tính bằng code từ dữ liệu gốc. Câu source: real do người dùng tự thêm\n"
        "# (được giữ nguyên khi chạy lại build.py). Kiểm tra: eval/tools/validate.py\n"
    )
    body = yaml.safe_dump(out + real, allow_unicode=True, sort_keys=False, width=1000)
    QUESTIONS_PATH.write_text(header + body, encoding="utf-8", newline="\n")
    with open(MANIFEST_PATH, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(
            [
                "file",
                "domain",
                "layout",
                "n_rows",
                "seed",
                "split",
                "n_questions",
                "details",
            ]
        )
        for r in records:
            w.writerow([r["file"], r["domain"], ";".join(r["layout"]), r["n_rows"], r["seed"],
                        r["split"], len(r["questions"]), r["details"]])  # fmt: skip
    print(
        f"Đã ghi {len(out)} câu synthetic (+{len(real)} câu real) vào {QUESTIONS_PATH.relative_to(DATASET_DIR.parent)}"
    )


def summary(records: list[dict]) -> None:
    feats = Counter(f for r in records for f in r["layout"])
    cats = Counter(q["category"] for r in records for q in r["questions"])
    splits = Counter(r["split"] for r in records)
    qsplits = Counter(r["split"] for r in records for _ in r["questions"])
    print("Đặc điểm bố cục:", dict(sorted(feats.items())))
    print("Loại câu hỏi:", dict(sorted(cats.items())))
    print("Split (file):", dict(splits), " (câu hỏi):", dict(qsplits))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument(
        "--no-excel", action="store_true", help="không dùng Excel tính lại công thức"
    )
    ap.add_argument("--skip-verify", action="store_true")
    ap.add_argument("--limit", type=int, help="chỉ sinh N file đầu (để thử)")
    args = ap.parse_args()
    records = build(args.no_excel, args.limit)
    write_outputs(records)
    summary(records)
    if not args.skip_verify:
        import verify

        return verify.main([])
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
