"""Lệnh debug: uv run python -m excel2md.reader <file> [--cells N]

In tóm tắt từng sheet ra stdout (công cụ debug, không phải lõi xử lý).
"""

from __future__ import annotations

import argparse
import logging
import sys
from collections.abc import Sequence

from openpyxl.utils import get_column_letter

from . import ReaderError, Workbook, read_workbook


def _range_ref(min_row: int, min_col: int, max_row: int, max_col: int) -> str:
    return (
        f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"
    )


def format_summary(wb: Workbook, max_cells: int = 0) -> str:
    """Tạo chuỗi tóm tắt workbook."""
    lines = [f"File: {wb.path}", f"Số sheet: {len(wb.sheets)}"]
    for i, s in enumerate(wb.sheets, start=1):
        formulas = sum(1 for c in s.cells.values() if c.formula)
        missing = sum(1 for c in s.cells.values() if c.value_missing)
        lines.append("")
        lines.append(f"[{i}] Sheet '{s.name}'" + (" (ẨN)" if s.hidden else ""))
        lines.append(f"    Vùng dữ liệu: {s.used_range or '(trống)'}")
        lines.append(f"    Kích thước: {s.n_rows} dòng x {s.n_cols} cột")
        lines.append(
            f"    Số ô có dữ liệu: {len(s.cells)}; công thức: {formulas}; "
            f"thiếu giá trị cache: {missing}"
        )
        merged = ", ".join(_range_ref(*m) for m in s.merged_ranges) or "không có"
        lines.append(f"    Ô gộp ({len(s.merged_ranges)}): {merged}")
        for c in list(s.cells.values())[:max_cells]:
            extra = f" công thức={c.formula}" if c.formula else ""
            lines.append(
                f"      {c.ref}: {c.value!r} [{c.data_type}, {c.number_format}]{extra}"
            )
    if wb.warnings:
        lines.append("")
        lines.append("Cảnh báo:")
        lines.extend(f"  - {w}" for w in wb.warnings)
    return "\n".join(lines)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="python -m excel2md.reader", description="In tóm tắt file Excel/CSV."
    )
    parser.add_argument("file", help="Đường dẫn file .xlsx, .xlsm, .xls hoặc .csv")
    parser.add_argument(
        "--cells", type=int, default=0, help="In thêm N ô đầu tiên của mỗi sheet"
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="Log chi tiết")
    args = parser.parse_args(argv)

    # Console Windows có thể không phải UTF-8
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    # Cảnh báo đã nằm trong tóm tắt, log chỉ hiện khi --verbose
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.ERROR,
        format="%(levelname)s %(name)s: %(message)s",
        stream=sys.stderr,
    )
    try:
        wb = read_workbook(args.file)
    except ReaderError as e:
        print(f"Lỗi: {e}", file=sys.stderr)
        return 1
    print(format_summary(wb, args.cells))
    return 0


if __name__ == "__main__":
    sys.exit(main())
