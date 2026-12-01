"""Nối các bước của lõi: reader -> detect -> transform (headers/merges, clean) -> Document.

cli.py và server/ chỉ gọi convert(), không chứa logic xử lý.
"""

from __future__ import annotations

import logging
from pathlib import Path

from excel2md.detect import RegionKind, detect_regions
from excel2md.export.models import ConvertOptions, Document, SheetDoc
from excel2md.reader import Sheet, Workbook, read_workbook
from excel2md.transform import clean_table, flatten_sheet

logger = logging.getLogger(__name__)


def convert(path: str | Path, options: ConvertOptions | None = None) -> Document:
    """Đọc file và xử lý toàn bộ thành Document. Lỗi đọc file: ReaderError."""
    return build_document(read_workbook(path), options)


def build_document(wb: Workbook, options: ConvertOptions | None = None) -> Document:
    """Xử lý một Workbook đã đọc thành Document; mọi cảnh báo gom vào Document.warnings."""
    options = options or ConvertOptions()
    doc = Document(source=wb.path, warnings=list(wb.warnings))
    for sheet in wb.sheets:
        if sheet.hidden and not options.include_hidden:
            doc.warnings.append(
                f"Bỏ qua sheet ẩn '{sheet.name}' (bật tùy chọn xuất sheet ẩn để xem)."
            )
            continue
        try:
            sheet_doc = process_sheet(sheet, options)
        except Exception as e:
            # Một sheet lỗi không làm hỏng cả file; chi tiết ghi vào log
            logger.debug("Lỗi khi xử lý sheet %s", sheet.name, exc_info=True)
            doc.warnings.append(
                f"Không xử lý được sheet '{sheet.name}': {type(e).__name__}."
            )
            continue
        if sheet_doc.is_empty:
            doc.warnings.append(f"Sheet '{sheet.name}' trống.")
        doc.sheets.append(sheet_doc)
    logger.info(
        "Đã xử lý %s: %d sheet, %d bảng, %d cảnh báo",
        wb.path.name,
        len(doc.sheets),
        doc.n_tables,
        len(doc.warnings),
    )
    return doc


def process_sheet(sheet: Sheet, options: ConvertOptions) -> SheetDoc:
    """Phát hiện vùng, làm phẳng và làm sạch các bảng của một sheet."""
    regions = detect_regions(sheet, options.min_blank_rows)
    descriptions = [r for r in regions if r.kind is RegionKind.DESCRIPTION]
    tables = [clean_table(flat, sheet) for flat in flatten_sheet(sheet, regions)]
    formulas: dict[tuple[int, int], str] = {}
    if options.include_formulas:
        formulas = {
            pos: cell.formula
            for pos, cell in sheet.cells.items()
            if cell.formula is not None
        }
    return SheetDoc(
        name=sheet.name,
        hidden=sheet.hidden,
        descriptions=descriptions,
        tables=tables,
        formulas=formulas,
    )
