"""Dựng ma trận "ô có dữ liệu" của một sheet."""

from __future__ import annotations

import numpy as np

from excel2md.reader import Sheet


def build_occupancy(sheet: Sheet) -> np.ndarray:
    """Ma trận bool kích thước (n_rows, n_cols); phần tử [r-1, c-1] ứng với ô (r, c).

    Ô gộp được tô kín toàn vùng nếu ô trên-trái có dữ liệu, để vùng gộp không bị cắt rời.
    Ô gộp rỗng (chỉ dùng để định dạng) bị bỏ qua để không sinh vùng ảo.
    """
    grid = np.zeros((sheet.n_rows, sheet.n_cols), dtype=bool)
    for r, c in sheet.cells:
        grid[r - 1, c - 1] = True
    for min_r, min_c, max_r, max_c in sheet.merged_ranges:
        if (min_r, min_c) in sheet.cells:
            grid[min_r - 1 : max_r, min_c - 1 : max_c] = True
    return grid
