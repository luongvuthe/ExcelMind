"""Giao diện dòng lệnh: excel2md convert <file|thư mục> [--out] [--max-rows] ...

Chỉ gọi pipeline và export, không chứa logic xử lý. Thông báo cho người dùng bằng tiếng Việt.
"""

from __future__ import annotations

import logging
import sys
from pathlib import Path
from typing import Annotated

import typer

from excel2md.export import DEFAULT_MAX_ROWS, ConvertOptions, render_markdown
from excel2md.pipeline import convert as convert_file
from excel2md.reader import EXCEL_LOCK_PREFIX, SUPPORTED_EXTENSIONS, ReaderError

logger = logging.getLogger(__name__)

app = typer.Typer(
    add_completion=False,
    no_args_is_help=True,
    help="ExcelMind: chuyển file Excel/CSV sang Markdown kèm schema cho AI.",
)


@app.callback()
def main(
    verbose: Annotated[
        bool, typer.Option("--verbose", "-v", help="Ghi log chi tiết ra stderr.")
    ] = False,
) -> None:
    """ExcelMind: chuyển file Excel/CSV sang Markdown kèm schema cho AI."""
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.ERROR,
        format="%(levelname)s %(name)s: %(message)s",
        stream=sys.stderr,
        force=True,
    )


def find_inputs(folder: Path) -> list[Path]:
    """Mọi file được hỗ trợ trong thư mục (đệ quy), bỏ file khóa tạm ~$ của Excel."""
    return sorted(
        p
        for p in folder.rglob("*")
        if p.is_file()
        and p.suffix.lower() in SUPPORTED_EXTENSIONS
        and not p.name.startswith(EXCEL_LOCK_PREFIX)
    )


def _is_dir_target(out: Path) -> bool:
    return out.is_dir() or (not out.exists() and out.suffix.lower() != ".md")


def plan_outputs(path: Path, out: Path | None) -> list[tuple[Path, Path]]:
    """Ghép (file nguồn, file .md đích).

    - Một file: mặc định <tên>.md cạnh file gốc; --out là file .md hoặc thư mục đích.
    - Thư mục: mặc định .md cạnh từng file; --out là thư mục đích, giữ cấu trúc thư mục con.
    Hai file trùng tên khác đuôi (a.xlsx, a.csv) thì file sau ghi thành a.csv.md.
    """
    if path.is_dir():
        sources = find_inputs(path)
        pairs = []
        for src in sources:
            base = (out / src.relative_to(path)) if out is not None else src
            pairs.append((src, base.parent, src))
    else:
        if out is not None and not _is_dir_target(out):
            return [(path, out)]
        pairs = [(path, out if out is not None else path.parent, path)]

    result: list[tuple[Path, Path]] = []
    used: set[Path] = set()
    for src, folder, name_src in pairs:
        target = folder / f"{name_src.stem}.md"
        if target in used:
            target = folder / f"{name_src.name}.md"
        used.add(target)
        result.append((src, target))
    return result


def _error(message: str) -> None:
    typer.echo(f"Lỗi: {message}", err=True)


@app.command()
def convert(
    path: Annotated[
        Path, typer.Argument(help="File .xlsx/.xlsm/.xls/.csv hoặc thư mục.")
    ],
    out: Annotated[
        Path | None,
        typer.Option(
            "--out",
            "-o",
            help="File .md đích (khi chuyển một file) hoặc thư mục đích.",
        ),
    ] = None,
    max_rows: Annotated[
        int,
        typer.Option(
            "--max-rows", min=1, help="Bảng dài hơn số dòng này thì xuất rút gọn."
        ),
    ] = DEFAULT_MAX_ROWS,
    include_formulas: Annotated[
        bool,
        typer.Option("--include-formulas", help="In công thức cạnh giá trị của ô."),
    ] = False,
    include_hidden: Annotated[
        bool, typer.Option("--include-hidden", help="Xuất cả sheet ẩn.")
    ] = False,
) -> None:
    """Chuyển file (hoặc mọi file trong thư mục) sang Markdown."""
    if not path.exists():
        _error(f"Không tìm thấy '{path}'.")
        raise typer.Exit(1)
    pairs = plan_outputs(path, out)
    if not pairs:
        _error(f"Thư mục '{path}' không có file .xlsx, .xlsm, .xls hoặc .csv nào.")
        raise typer.Exit(1)

    options = ConvertOptions(
        max_rows=max_rows,
        include_formulas=include_formulas,
        include_hidden=include_hidden,
    )
    failed = 0
    for src, target in pairs:
        try:
            doc = convert_file(src, options)
            text = render_markdown(doc, max_rows=max_rows)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(text, encoding="utf-8", newline="\n")
        except ReaderError as e:
            failed += 1
            _error(str(e))
            continue
        except OSError as e:
            failed += 1
            logger.debug("Lỗi ghi file %s", target, exc_info=True)
            _error(f"Không ghi được '{target}': {e.strerror or type(e).__name__}.")
            continue
        typer.echo(
            f"Đã ghi {target} ({len(doc.sheets)} sheet, {doc.n_tables} bảng, "
            f"{len(doc.warnings)} cảnh báo)"
        )
    if len(pairs) > 1:
        typer.echo(f"Xong: {len(pairs) - failed}/{len(pairs)} file thành công.")
    if failed:
        raise typer.Exit(1)


def run() -> None:
    """Entry point của lệnh excel2md: đặt stdout/stderr UTF-8 rồi chạy Typer.

    Phải làm trước khi Typer in bất cứ gì (kể cả --help), vì console Windows có thể dùng
    cp1252 và không in được tiếng Việt.
    """
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    app()


if __name__ == "__main__":
    run()
