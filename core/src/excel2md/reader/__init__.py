"""Bước 1 của pipeline: đọc file Excel/CSV thành Workbook.

Dùng: read_workbook(path). Lỗi đọc file được báo bằng ReaderError (thông báo tiếng Việt).
"""

from __future__ import annotations

import logging
from collections.abc import Callable
from pathlib import Path

from .csv_reader import read_csv
from .errors import ReaderError
from .models import Cell, CellType, MergedRange, Sheet, Workbook
from .xls_reader import read_xls
from .xlsx_reader import read_xlsx

__all__ = [
    "SUPPORTED_EXTENSIONS",
    "Cell",
    "CellType",
    "MergedRange",
    "ReaderError",
    "Sheet",
    "Workbook",
    "read_workbook",
]

logger = logging.getLogger(__name__)

READERS: dict[str, Callable[[Path], Workbook]] = {
    ".xlsx": read_xlsx,
    ".xlsm": read_xlsx,
    ".xls": read_xls,
    ".csv": read_csv,
}
SUPPORTED_EXTENSIONS = tuple(READERS)

# Excel tạo file "~$<tên>" khi đang mở file, đây không phải file dữ liệu
EXCEL_LOCK_PREFIX = "~$"


def read_workbook(path: str | Path) -> Workbook:
    """Đọc file .xlsx, .xlsm, .xls hoặc .csv; chọn reader theo đuôi file."""
    path = Path(path)
    if not path.exists():
        raise ReaderError(f"Không tìm thấy file '{path}'.")
    if not path.is_file():
        raise ReaderError(f"'{path}' không phải là file.")
    if path.name.startswith(EXCEL_LOCK_PREFIX):
        raise ReaderError(
            f"'{path.name}' là file khóa tạm do Excel tạo khi đang mở file, không phải dữ liệu."
        )

    ext = path.suffix.lower()
    reader = READERS.get(ext)
    if reader is None:
        supported = ", ".join(SUPPORTED_EXTENSIONS)
        raise ReaderError(
            f"Không hỗ trợ định dạng '{ext or '(không có đuôi)'}' của file '{path.name}'. "
            f"Chỉ hỗ trợ: {supported}."
        )

    try:
        if path.stat().st_size == 0 and ext != ".csv":
            raise ReaderError(f"File '{path.name}' rỗng (0 byte).")
        workbook = reader(path)
    except ReaderError:
        raise
    except PermissionError as e:
        raise ReaderError(
            f"Không có quyền đọc file '{path.name}' hoặc file đang bị chương trình khác khóa."
        ) from e
    except Exception as e:
        # Không để lộ traceback cho người dùng; chi tiết ghi vào log
        logger.debug("Lỗi không mong đợi khi đọc %s", path, exc_info=True)
        raise ReaderError(
            f"Không đọc được file '{path.name}': {type(e).__name__}."
        ) from e

    logger.info(
        "Đã đọc %s: %d sheet, %d cảnh báo",
        path.name,
        len(workbook.sheets),
        len(workbook.warnings),
    )
    return workbook
