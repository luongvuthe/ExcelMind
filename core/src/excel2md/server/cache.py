"""Cache Workbook/Document theo (đường dẫn, mtime, kích thước): file không đổi thì không đọc lại.

File đổi thì đọc lại Workbook, tính hash từng sheet và chỉ xử lý lại sheet có hash đổi; SheetDoc
của sheet không đổi lấy từ Document cũ trong bộ nhớ (P10). Dùng chung giữa các luồng xử lý
request; Document trong cache chỉ được đọc, không sửa.
"""

from __future__ import annotations

import logging
import threading
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path

from excel2md.export import ConvertOptions, Document
from excel2md.export.models import SheetDoc
from excel2md.incremental import workbook_hashes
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
class _Previous:
    """Kết quả của phiên bản file trước (không giữ Workbook): để dùng lại sheet không đổi."""

    hashes: dict[str, str]
    documents: dict[OptionsKey, Document]


@dataclass
class _Entry:
    stamp: tuple[int, int]  # (mtime_ns, size)
    workbook: Workbook
    hashes: dict[str, str]
    documents: dict[OptionsKey, Document] = field(default_factory=dict)
    previous: _Previous | None = None


@dataclass
class CacheResult:
    """Kết quả DocumentCache.load: Document và thông tin để cập nhật từng phần."""

    document: Document
    # True nếu Document lấy nguyên từ cache (không xử lý gì)
    cached: bool
    workbook: Workbook
    # Tên sheet -> hash của lần đọc hiện tại
    hashes: dict[str, str]
    # Các sheet vừa được xử lý lại (rỗng khi cached)
    rebuilt: list[str]


class DocumentCache:
    """Cache theo file; mỗi file có khóa riêng để hai request cùng file không đọc hai lần."""

    def __init__(self, max_files: int = MAX_CACHED_FILES) -> None:
        self._max = max_files
        self._entries: OrderedDict[str, _Entry] = OrderedDict()
        self._locks: dict[str, threading.Lock] = {}
        self._lock = threading.Lock()
        # Đếm số lần đọc file thật và số sheet đã xử lý (để test và log)
        self.reads = 0
        self.sheet_builds = 0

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
            old = self._entries.get(key)
            if old is not None and old.stamp == stamp:
                self._entries.move_to_end(key)
                return old
        workbook = read_workbook(path)
        self.reads += 1
        entry = _Entry(stamp=stamp, workbook=workbook, hashes=workbook_hashes(workbook))
        if old is not None and old.documents:
            entry.previous = _Previous(hashes=old.hashes, documents=old.documents)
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
        result = self.load(path, options)
        return result.document, result.cached

    def load(self, path: Path, options: ConvertOptions | None = None) -> CacheResult:
        """Như document() nhưng trả thêm Workbook, hash và danh sách sheet đã xử lý lại."""
        options = options or ConvertOptions()
        path = path.resolve()
        key = options_key(options)
        with self._file_lock(str(path)):
            entry = self._entry(path)
            doc = entry.documents.get(key)
            if doc is not None:
                return CacheResult(doc, True, entry.workbook, entry.hashes, [])
            reuse = self._reusable(entry, key)
            doc = build_document(entry.workbook, options, reuse=reuse)
            rebuilt = [s.name for s in doc.sheets if s.name not in reuse]
            self.sheet_builds += len(rebuilt)
            entry.documents[key] = doc
            if reuse or entry.previous is not None:
                logger.info(
                    "Cập nhật %s: xử lý lại %d sheet, dùng lại %d sheet",
                    path.name,
                    len(rebuilt),
                    len(reuse),
                )
            return CacheResult(doc, False, entry.workbook, entry.hashes, rebuilt)

    @staticmethod
    def _reusable(entry: _Entry, key: OptionsKey) -> dict[str, SheetDoc]:
        """SheetDoc của phiên bản trước cho các sheet có hash không đổi (dùng một lần)."""
        prev = entry.previous
        if prev is None:
            return {}
        old_doc = prev.documents.pop(key, None)
        if not prev.documents:
            entry.previous = None
        if old_doc is None:
            return {}
        return {
            s.name: s
            for s in old_doc.sheets
            if prev.hashes.get(s.name) == entry.hashes.get(s.name)
        }

    def clear(self) -> None:
        with self._lock:
            self._entries.clear()
            self._locks.clear()
