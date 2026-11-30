"""Đọc .csv: tự nhận diện bảng mã và dấu phân cách.

Mọi giá trị giữ nguyên dạng chuỗi; chuẩn hóa số/ngày là việc của bước transform.
"""

from __future__ import annotations

import csv
import io
import logging
import unicodedata
from collections import Counter
from pathlib import Path

from charset_normalizer import from_bytes

from .models import Cell, Sheet, Workbook, compute_bounds, has_content

logger = logging.getLogger(__name__)

# Dấu phân cách được thử, theo thứ tự ưu tiên khi hòa điểm
DELIMITERS: tuple[str, ...] = (",", ";", "\t")
# Số dòng đầu dùng để đoán dấu phân cách
SNIFF_LINES = 50
# Bảng mã dự phòng khi không đoán được (CSV cũ ở Việt Nam thường là cp1258)
FALLBACK_ENCODING = "cp1258"


def read_csv(path: Path) -> Workbook:
    """Đọc file .csv thành Workbook có một sheet (tên sheet = tên file không đuôi)."""
    data = path.read_bytes()
    result = Workbook(path=path)
    text, encoding = decode_bytes(data, result.warnings, path.name)
    delimiter = guess_delimiter(text)
    logger.debug("%s: bảng mã %s, phân cách %r", path.name, encoding, delimiter)

    cells: dict[tuple[int, int], Cell] = {}
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    for r, row in enumerate(reader, start=1):
        for c, value in enumerate(row, start=1):
            if has_content(value):
                cells[(r, c)] = Cell(row=r, col=c, value=value, data_type="string")

    n_rows, n_cols = compute_bounds(cells, [])
    result.sheets.append(
        Sheet(name=path.stem, hidden=False, n_rows=n_rows, n_cols=n_cols, cells=cells)
    )
    if not cells:
        result.warnings.append(f"File '{path.name}' không có dữ liệu.")
    return result


def decode_bytes(data: bytes, warnings: list[str], name: str) -> tuple[str, str]:
    """Giải mã bytes thành chuỗi Unicode NFC; trả về (chuỗi, tên bảng mã).

    Thứ tự: UTF-8 có BOM -> UTF-8 -> charset-normalizer -> cp1258 (thay ký tự lỗi).
    Chuẩn hóa NFC vì cp1258 giải mã ra dấu thanh dạng tổ hợp.
    """
    if data.startswith(b"\xef\xbb\xbf"):
        text, encoding = data[3:].decode("utf-8", errors="replace"), "utf-8-sig"
    else:
        try:
            text, encoding = data.decode("utf-8"), "utf-8"
        except UnicodeDecodeError:
            best = from_bytes(data).best()
            if best is not None:
                text, encoding = str(best), best.encoding
            else:
                text = data.decode(FALLBACK_ENCODING, errors="replace")
                encoding = FALLBACK_ENCODING
                warnings.append(
                    f"Không nhận diện được bảng mã của '{name}', đã thử đọc bằng "
                    f"{FALLBACK_ENCODING}; một số ký tự có thể bị lỗi."
                )
    return unicodedata.normalize("NFC", text), encoding


def guess_delimiter(text: str) -> str:
    """Chọn dấu phân cách cho số cột ổn định nhất giữa các dòng đầu.

    Điểm = (tỉ lệ dòng có số cột bằng số cột phổ biến nhất, số cột phổ biến nhất).
    Dấu chỉ cho ra 1 cột thì bị loại.
    """
    sample = "\n".join(text.splitlines()[:SNIFF_LINES])
    best_delim, best_score = DELIMITERS[0], (0.0, 0)
    for delim in DELIMITERS:
        try:
            rows = list(csv.reader(io.StringIO(sample, newline=""), delimiter=delim))
        except csv.Error:
            continue
        counts = [len(row) for row in rows if any(v.strip() for v in row)]
        if not counts:
            continue
        mode, freq = Counter(counts).most_common(1)[0]
        if mode <= 1:
            continue
        score = (freq / len(counts), mode)
        if score > best_score:
            best_delim, best_score = delim, score
    return best_delim
