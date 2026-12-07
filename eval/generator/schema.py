"""Hằng số dùng chung giữa bộ sinh dữ liệu và công cụ kiểm tra (eval/tools)."""

from __future__ import annotations

from pathlib import Path

EVAL_DIR = Path(__file__).resolve().parents[1]
DATASET_DIR = EVAL_DIR / "dataset"
FILES_DIR = DATASET_DIR / "files"
REAL_DIR = FILES_DIR / "real"  # file thật do người dùng tự thêm
TRUTH_DIR = DATASET_DIR / "truth"  # đáp án gốc + vị trí ô, KHÔNG đưa cho hệ thống
QUESTIONS_PATH = DATASET_DIR / "questions.yaml"
MANIFEST_PATH = DATASET_DIR / "manifest.csv"

FEATURES = [
    "simple", "offset", "merged_rows", "multi_header", "multi_table", "form",
    "totals", "vn_formats", "multi_sheet", "noise", "large", "csv",
    "side_note", "merged_data", "xls", "hidden_conflict",
    "formula_no_cache",
]  # fmt: skip
CATEGORIES = ["lookup", "aggregate", "count", "compare", "filter", "cross_sheet"]
ANSWER_TYPES = ["number", "percent", "text", "list", "date"]
NUMERIC_TYPES = {"number", "percent"}
SPLITS = ["dev", "test"]
SOURCES = ["synthetic", "real"]
FIELDS = [
    "id", "file", "sheet", "question", "answer", "answer_type", "tolerance",
    "category", "layout", "split", "source", "verified",
]  # fmt: skip
