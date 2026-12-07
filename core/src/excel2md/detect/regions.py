"""Tìm các vùng ô liền nhau trên sheet và phân loại chúng."""

from __future__ import annotations

import numpy as np
from scipy import ndimage

from excel2md.reader import Sheet, Workbook

from .classify import classify_region, region_text
from .grid import build_occupancy
from .models import Region, RegionKind
from .stitch import Piece, stitch_pieces

# Số dòng trống liên tiếp tối thiểu để tách 2 vùng theo chiều dọc
DEFAULT_MIN_BLANK_ROWS = 1
# Kết nối 8 hướng (kể cả chéo)
EIGHT_CONNECTIVITY = np.ones((3, 3), dtype=bool)

# (min_row, min_col, max_row, max_col), chỉ số từ 1
Box = tuple[int, int, int, int]


def _bridge_row_gaps(grid: np.ndarray, min_blank_rows: int) -> np.ndarray:
    """Kéo dài mỗi ô xuống (min_blank_rows - 1) dòng để lấp khoảng trống ngắn hơn ngưỡng.

    ndimage.label chỉ nhận structure 3x3 nên không thể nới khoảng cách trực tiếp.
    """
    bridged = grid.copy()
    for shift in range(1, min_blank_rows):
        if shift >= grid.shape[0]:
            break
        bridged[shift:] |= grid[:-shift]
    return bridged


def find_boxes(
    grid: np.ndarray, min_blank_rows: int = DEFAULT_MIN_BLANK_ROWS
) -> list[Box]:
    """Bounding box của các vùng liền nhau (đã gộp các box chồng lấn), theo thứ tự đọc."""
    if min_blank_rows < 1:
        raise ValueError("min_blank_rows phải >= 1")
    if not grid.any():
        return []
    labels, n = ndimage.label(
        _bridge_row_gaps(grid, min_blank_rows), structure=EIGHT_CONNECTIVITY
    )
    # Chỉ lấy ô gốc để phần kéo dài không làm phình bounding box
    labels = np.where(grid, labels, 0)
    boxes: list[Box] = []
    for sl in ndimage.find_objects(labels, max_label=n):
        if sl is not None:
            rows, cols = sl
            boxes.append((rows.start + 1, cols.start + 1, rows.stop, cols.stop))
    return sorted(merge_overlapping(boxes))


def _overlaps(a: Box, b: Box) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


def merge_overlapping(boxes: list[Box]) -> list[Box]:
    """Gộp lặp các box chồng lấn nhau cho đến khi không còn cặp nào chồng lấn."""
    result = list(boxes)
    changed = True
    while changed:
        changed = False
        for i in range(len(result)):
            for j in range(i + 1, len(result)):
                a, b = result[i], result[j]
                if _overlaps(a, b):
                    result[i] = (
                        min(a[0], b[0]),
                        min(a[1], b[1]),
                        max(a[2], b[2]),
                        max(a[3], b[3]),
                    )
                    del result[j]
                    changed = True
                    break
            if changed:
                break
    return result


def detect_regions(
    sheet: Sheet, min_blank_rows: int = DEFAULT_MIN_BLANK_ROWS
) -> list[Region]:
    """Các vùng của một sheet, sắp theo thứ tự đọc (trên xuống, trái sang)."""
    pieces = [
        Piece(box, classify_region(sheet, *box))
        for box in find_boxes(build_occupancy(sheet), min_blank_rows)
    ]
    # Nối mảnh của cùng một bảng bị cột trống / dòng trống chen giữa cắt rời
    regions: list[Region] = []
    for piece in stitch_pieces(sheet, pieces):
        kind, box = piece.kind, piece.box
        text = region_text(sheet, *box) if kind is RegionKind.DESCRIPTION else None
        regions.append(Region(kind, sheet.name, *box, text=text))
    return regions


def detect_workbook(
    wb: Workbook, min_blank_rows: int = DEFAULT_MIN_BLANK_ROWS
) -> dict[str, list[Region]]:
    """Các vùng của mọi sheet: tên sheet -> danh sách vùng (giữ thứ tự sheet)."""
    return {s.name: detect_regions(s, min_blank_rows) for s in wb.sheets}
