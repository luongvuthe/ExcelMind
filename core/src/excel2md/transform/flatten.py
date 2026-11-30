"""Nối các bước của P3: tên bảng -> tầng tiêu đề -> tên cột phẳng -> phần dữ liệu."""

from __future__ import annotations

import logging

from excel2md.detect import Region, RegionKind
from excel2md.reader import Sheet

from .headers import detect_header_rows, detect_title, flatten_header
from .merges import MergeMap, fill_data_rows
from .models import FlatTable

logger = logging.getLogger(__name__)


def flatten_region(sheet: Sheet, region: Region) -> FlatTable:
    """Làm phẳng một vùng TABLE thành FlatTable."""
    if region.kind is not RegionKind.TABLE:
        raise ValueError(
            f"Chỉ làm phẳng được vùng TABLE, nhận {region.kind} {region.ref}"
        )
    merges = MergeMap(sheet.merged_ranges, region)
    title_rows, title = detect_title(sheet, region, merges)
    header_start = region.min_row + title_rows
    header_rows = detect_header_rows(sheet, region, header_start, merges)
    columns = flatten_header(sheet, region, header_start, header_rows, merges)
    rows, source_rows, data_merges = fill_data_rows(
        sheet, region, header_start + header_rows, merges
    )
    logger.debug(
        "%s %s: %d dòng tên bảng, %d tầng tiêu đề, %d dòng dữ liệu",
        sheet.name,
        region.ref,
        title_rows,
        header_rows,
        len(rows),
    )
    return FlatTable(
        sheet_name=sheet.name,
        region=region,
        columns=columns,
        rows=rows,
        header_rows=header_rows,
        source_rows=source_rows,
        title=title,
        title_rows=title_rows,
        data_merges=data_merges,
    )


def flatten_sheet(sheet: Sheet, regions: list[Region]) -> list[FlatTable]:
    """Làm phẳng mọi vùng TABLE của sheet (bỏ qua vùng DESCRIPTION), giữ thứ tự."""
    return [flatten_region(sheet, r) for r in regions if r.kind is RegionKind.TABLE]
