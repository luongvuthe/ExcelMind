"""Cache Workbook/Document theo (đường dẫn, mtime, kích thước): file không đổi thì không đọc lại.

Dùng chung giữa các luồng xử lý request; Document trong cache chỉ được đọc, không sửa.
"""

from __future__ import annotations

import logging
import threading
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path

from excel2md.export import ConvertOptions, Document
from excel2md.pipeline import build_document
from excel2md.reader import Workbook, read_workbook

logger = logging.getLogger(__name__)

# Số file giữ trong cache (bỏ file dùng lâu nhất khi vượt)
MAX_CACHED_FILES = 16

# Các tùy chọn ảnh hưởng tới Document (max_rows chỉ ảnh hưởng lúc xuất Markdown)
OptionsKey = tuple[bool, bool, int]


def options_key(options: ConvertOptions) -> OptionsKey:
    return (options.include_formulas, options.include_hidden, options.min_blank_rows)


@dataclass
class _Entry:
    stamp: tuple[int, int]  # (mtime_ns, size)
    workbook: Workbook
    documents: dict[OptionsKey, Document] = field(default_factory=dict)


class DocumentCache:
    """Cache theo file; mỗi file có khóa riêng để hai request cùng file không đọc hai lần."""

    def __init__(self, max_files: int = MAX_CACHED_FILES) -> None:
        self._max = max_files
        self._entries: OrderedDict[str, _Entry] = OrderedDict()
        self._locks: dict[str, threading.Lock] = {}
        self._lock = threading.Lock()
        # Đếm số lần đọc file thật (để test và log)
        self.reads = 0

    def _file_lock(self, key: str) -> threading.Lock:
        with self._lock:
            return self._locks.setdefault(key, threading.Lock())

    @staticmethod
    def _stamp(path: Path) -> tuple[int, int]:
        st = path.stat()
        return st.st_mtime_ns, st.st_size

    def _entry(self, path: Path) -> _Entry:
        """Entry còn mới của file; file đổi (mtime/kích thước) thì đọc lại. Gọi khi giữ khóa file."""
        key = str(path)
        stamp = self._stamp(path)
        with self._lock:
            entry = self._entries.get(key)
            if entry is not None and entry.stamp == stamp:
                self._entries.move_to_end(key)
                return entry
        workbook = read_workbook(path)
        self.reads += 1
        entry = _Entry(stamp=stamp, workbook=workbook)
        with self._lock:
            self._entries[key] = entry
            self._entries.move_to_end(key)
            while len(self._entries) > self._max:
                old, _ = self._entries.popitem(last=False)
                self._locks.pop(old, None)
        logger.info("Đã đọc và cache %s", path.name)
        return entry

    def workbook(self, path: Path) -> Workbook:
        path = path.resolve()
        with self._file_lock(str(path)):
            return self._entry(path).workbook

    def document(
        self, path: Path, options: ConvertOptions | None = None
    ) -> tuple[Document, bool]:
        """Document của file; trả thêm cờ True nếu lấy từ cache (không xử lý lại)."""
        options = options or ConvertOptions()
        path = path.resolve()
        key = options_key(options)
        with self._file_lock(str(path)):
            entry = self._entry(path)
            doc = entry.documents.get(key)
            if doc is not None:
                return doc, True
            doc = build_document(entry.workbook, options)
            entry.documents[key] = doc
            return doc, False

    def clear(self) -> None:
        with self._lock:
            self._entries.clear()
            self._locks.clear()
