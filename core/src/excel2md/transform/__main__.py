"""Lệnh debug: uv run python -m excel2md.transform <file> [--rows N]

In các bảng đã làm phẳng của từng sheet ra stdout (công cụ debug, không phải lõi xử lý).
"""

from __future__ import annotations

import argparse
import logging
import sys
from collections.abc import Sequence

from excel2md.detect import DEFAULT_MIN_BLANK_ROWS, detect_workbook
from excel2md.reader import ReaderError, read_workbook

from . import FlatTable, flatten_sheet

DEFAULT_PREVIEW_ROWS = 5


def format_table(table: FlatTable, n_rows: int) -> list[str]:
    lines = [
        (
            f"  Bảng {table.region.ref}: {table.header_rows} tầng tiêu đề, "
            f"{len(table.rows)} dòng dữ liệu"
        )
    ]
    if table.title:
        lines.append(f"    Tên bảng: {table.title.replace(chr(10), ' / ')}")
    lines.append("    Cột: " + " | ".join(table.columns))
    for src, row in list(zip(table.source_rows, table.rows, strict=True))[:n_rows]:
        cells = ["" if v is None else str(v) for v in row]
        lines.append(f"    [{src}] " + " | ".join(cells))
    if len(table.rows) > n_rows:
        lines.append(f"    ... (còn {len(table.rows) - n_rows} dòng)")
    if table.data_merges:
        lines.append(f"    Ô gộp ngang trong dữ liệu: {table.data_merges}")
    return lines


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="python -m excel2md.transform",
        description="In các bảng đã làm phẳng (ô gộp, tiêu đề nhiều tầng).",
    )
    parser.add_argument("file", help="Đường dẫn file .xlsx, .xlsm, .xls hoặc .csv")
    parser.add_argument(
        "--rows",
        type=int,
        default=DEFAULT_PREVIEW_ROWS,
        help="Số dòng dữ liệu in ra mỗi bảng (mặc định %(default)s)",
    )
    parser.add_argument(
        "--min-blank-rows",
        type=int,
        default=DEFAULT_MIN_BLANK_ROWS,
        help="Số dòng trống tối thiểu để tách 2 vùng (mặc định %(default)s)",
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="Log chi tiết")
    args = parser.parse_args(argv)
    if args.min_blank_rows < 1:
        parser.error("--min-blank-rows phải >= 1")

    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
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

    lines = [f"File: {wb.path}"]
    regions_by_sheet = detect_workbook(wb, args.min_blank_rows)
    for sheet in wb.sheets:
        tables = flatten_sheet(sheet, regions_by_sheet[sheet.name])
        lines.append(f"Sheet '{sheet.name}': {len(tables)} bảng")
        for table in tables:
            lines.extend(format_table(table, args.rows))
    print("\n".join(lines))
    return 0


if __name__ == "__main__":
    sys.exit(main())
