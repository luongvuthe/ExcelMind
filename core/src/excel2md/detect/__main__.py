"""Lệnh debug: uv run python -m excel2md.detect <file> [--min-blank-rows N]

In danh sách vùng của từng sheet ra stdout (công cụ debug, không phải lõi xử lý).
"""

from __future__ import annotations

import argparse
import logging
import sys
from collections.abc import Sequence

from excel2md.reader import ReaderError, read_workbook

from . import DEFAULT_MIN_BLANK_ROWS, Region, RegionKind, detect_workbook

# Độ dài tối đa của chữ mô tả in ra trên một dòng
TEXT_PREVIEW_CHARS = 80


def format_region(region: Region) -> str:
    line = f"    {region.kind.value:<12} {region.ref}"
    if region.kind is RegionKind.DESCRIPTION and region.text:
        text = region.text.replace("\n", " / ")
        if len(text) > TEXT_PREVIEW_CHARS:
            text = text[: TEXT_PREVIEW_CHARS - 3] + "..."
        line += f"  {text}"
    return line


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="python -m excel2md.detect",
        description="In các vùng bảng/mô tả phát hiện được trong file Excel/CSV.",
    )
    parser.add_argument("file", help="Đường dẫn file .xlsx, .xlsm, .xls hoặc .csv")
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

    # Console Windows có thể không phải UTF-8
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
    for name, regions in detect_workbook(wb, args.min_blank_rows).items():
        lines.append(f"Sheet '{name}': {len(regions)} vùng")
        lines.extend(format_region(r) for r in regions)
    print("\n".join(lines))
    return 0


if __name__ == "__main__":
    sys.exit(main())
