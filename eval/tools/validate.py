"""Kiểm tra eval/dataset/questions.yaml hợp lệ.

Chạy (trong core/):  uv run --group eval python ../eval/tools/validate.py [đường dẫn yaml]

Câu source: real (file thật, đáp án tự điền) đặt file ở eval/dataset/files/real/ và ghi
file: real/<tên file>. Câu real chưa điền đáp án thì để answer: null, verified: false
(chỉ cảnh báo, không tính là lỗi).
"""

from __future__ import annotations

import csv
import sys
from collections import Counter
from datetime import date
from pathlib import Path

import xlrd
import yaml
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "generator"))

from schema import (
    ANSWER_TYPES,
    CATEGORIES,
    FEATURES,
    FIELDS,
    FILES_DIR,
    MANIFEST_PATH,
    NUMERIC_TYPES,
    QUESTIONS_PATH,
    SOURCES,
    SPLITS,
)

MAX_LIST = 5


def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def check_answer(q: dict) -> list[str]:
    errs = []
    at, ans, tol = q.get("answer_type"), q.get("answer"), q.get("tolerance")
    if at not in ANSWER_TYPES:
        return [f"answer_type '{at}' không thuộc {ANSWER_TYPES}"]
    if ans is None:
        return (
            []
            if q.get("source") == "real" and not q.get("verified")
            else ["thiếu answer"]
        )
    if at in NUMERIC_TYPES:
        if not is_number(ans):
            errs.append(f"answer phải là số, đang là {ans!r}")
        if not is_number(tol) or tol < 0:
            errs.append(f"tolerance phải là số >= 0, đang là {tol!r}")
    else:
        if tol is not None:
            errs.append("tolerance phải để trống (null) với đáp án không phải số")
        if at == "text" and (not isinstance(ans, str) or not ans.strip()):
            errs.append("answer kiểu text phải là chuỗi không rỗng")
        if at == "list":
            if (
                not isinstance(ans, list)
                or not ans
                or not all(isinstance(a, str) for a in ans)
            ):
                errs.append("answer kiểu list phải là danh sách chuỗi không rỗng")
            elif len(ans) > MAX_LIST and q.get("category") == "filter":
                errs.append(f"câu filter liệt kê tối đa {MAX_LIST} mục")
            elif len(set(ans)) != len(ans):
                errs.append("answer kiểu list có mục trùng nhau")
        if at == "date":
            try:
                date.fromisoformat(str(ans))
            except ValueError:
                errs.append(f"answer kiểu date phải là yyyy-mm-dd, đang là {ans!r}")
    return errs


def sheet_names(path: Path, cache: dict) -> list[str] | None:
    suffix = path.suffix.lower()
    if suffix not in (".xlsx", ".xlsm", ".xls"):
        return None
    if path not in cache:
        if suffix == ".xls":
            cache[path] = xlrd.open_workbook(str(path), on_demand=True).sheet_names()
        else:
            wb = load_workbook(path, read_only=True)
            cache[path] = wb.sheetnames
            wb.close()
    return cache[path]


def validate(path: Path) -> int:
    data = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not isinstance(data, list):
        print("[LỖI] questions.yaml phải là một danh sách câu hỏi")
        return 1
    manifest = {}
    if MANIFEST_PATH.exists():
        with open(MANIFEST_PATH, encoding="utf-8") as f:
            manifest = {r["file"]: r for r in csv.DictReader(f)}
    errors: list[str] = []
    warnings: list[str] = []
    ids: Counter = Counter()
    file_split: dict[str, set] = {}
    sheets_cache: dict = {}
    for n, q in enumerate(data, 1):
        if not isinstance(q, dict):
            errors.append(f"mục #{n}: không phải từ điển")
            continue
        qid = q.get("id", f"#{n}")
        ids[qid] += 1

        def err(msg: str, qid=qid) -> None:
            errors.append(f"{qid}: {msg}")

        missing = [k for k in FIELDS if k not in q]
        if missing:
            err(f"thiếu trường {missing}")
        extra = [k for k in q if k not in FIELDS]
        if extra:
            warnings.append(f"{qid}: trường lạ {extra}")
        if not isinstance(q.get("question"), str) or not q["question"].strip():
            err("question rỗng")
        if q.get("category") not in CATEGORIES:
            err(f"category '{q.get('category')}' không thuộc {CATEGORIES}")
        layout = q.get("layout")
        if not isinstance(layout, list) or not layout:
            err("layout phải là danh sách đặc điểm không rỗng")
        else:
            bad = [f for f in layout if f not in FEATURES]
            if bad:
                err(f"đặc điểm bố cục lạ {bad}")
        if q.get("split") not in SPLITS:
            err(f"split '{q.get('split')}' không thuộc {SPLITS}")
        source = q.get("source")
        if source not in SOURCES:
            err(f"source '{source}' không thuộc {SOURCES}")
        if not isinstance(q.get("verified"), bool):
            err("verified phải là true/false")
        for e in check_answer(q):
            err(e)
        if source == "real" and (q.get("answer") is None or not q.get("verified")):
            warnings.append(
                f"{qid}: câu real chưa có đáp án đã kiểm tra (verified: false)"
            )
        if source == "synthetic" and q.get("verified") is not True:
            err("câu synthetic phải có verified: true")

        fname = q.get("file")
        if not isinstance(fname, str):
            err("thiếu file")
            continue
        fpath = FILES_DIR / fname
        if not fpath.exists():
            err(f"không tìm thấy file {fpath}")
            continue
        file_split.setdefault(fname, set()).add(q.get("split"))
        sheet = q.get("sheet")
        names = sheet_names(fpath, sheets_cache)
        wanted = sheet if isinstance(sheet, list) else [sheet]
        if q.get("category") == "cross_sheet" and (
            not isinstance(sheet, list) or len(sheet) < 2
        ):
            err("câu cross_sheet cần sheet là danh sách >= 2 sheet")
        if names is None:
            if sheet is not None:
                err("file CSV phải để sheet: null")
        else:
            for s in wanted:
                if s not in names:
                    err(f"sheet '{s}' không có trong file (có: {names})")
        if source == "synthetic":
            row = manifest.get(fname)
            if row is None:
                err("file synthetic không có trong manifest.csv")
            else:
                if row["split"] != q.get("split"):
                    err(f"split khác manifest ({row['split']})")
                if row["layout"].split(";") != layout:
                    err("layout khác manifest")
    for qid, k in ids.items():
        if k > 1:
            errors.append(f"{qid}: id trùng {k} lần")
    for f, s in file_split.items():
        if len(s) > 1:
            errors.append(
                f"{f}: câu hỏi của cùng một file nằm ở nhiều split {sorted(s)}"
            )

    for w in warnings:
        print(f"[CẢNH BÁO] {w}")
    for e in errors:
        print(f"[LỖI] {e}")
    print(
        f"{len(data)} câu, {len(file_split)} file | "
        f"split {dict(Counter(q.get('split') for q in data))} | "
        f"source {dict(Counter(q.get('source') for q in data))}"
    )
    print(f"category {dict(Counter(q.get('category') for q in data))}")
    print(f"answer_type {dict(Counter(q.get('answer_type') for q in data))}")
    print("HỢP LỆ" if not errors else f"KHÔNG HỢP LỆ: {len(errors)} lỗi")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else QUESTIONS_PATH
    raise SystemExit(validate(target))
