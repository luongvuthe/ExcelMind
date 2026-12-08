"""Trạng thái đồng bộ lưu trên đĩa: .excel2md/<tên file gốc>.cache.json cạnh file .md.

Chỉ lưu hash từng sheet, bản chụp giá trị ô và số dòng dữ liệu từng bảng (để tóm tắt thay
đổi ở lần sau). KHÔNG lưu Document: Document đã xử lý chỉ giữ trong bộ nhớ của máy chủ.
"""

from __future__ import annotations

import json
import logging
import os
from dataclasses import dataclass, field
from importlib import metadata
from pathlib import Path
from typing import Any

from excel2md.export.models import ConvertOptions, Document
from excel2md.reader import Workbook

from .hashing import sheet_hash, sheet_snapshot

logger = logging.getLogger(__name__)

# Thư mục chứa file trạng thái (đã có trong .gitignore)
STATE_DIR = ".excel2md"
STATE_SUFFIX = ".cache.json"
# Tăng khi đổi cấu trúc file trạng thái
STATE_FORMAT = 1
# .gitignore tự tạo trong STATE_DIR: file trạng thái chép giá trị ô, không nên vào git của
# người dùng (kể cả repo không có .gitignore của ExcelMind).
STATE_GITIGNORE = "# Tạo bởi ExcelMind: bản chép dữ liệu ô, không commit.\n*\n"


def excel2md_version() -> str:
    try:
        return metadata.version("excel2md")
    except metadata.PackageNotFoundError:
        return "unknown"


def state_path(source: Path, markdown_path: Path) -> Path:
    """File trạng thái của `source`, đặt trong .excel2md/ cạnh file .md xuất ra."""
    return markdown_path.parent / STATE_DIR / f"{source.name}{STATE_SUFFIX}"


def options_list(options: ConvertOptions) -> list[Any]:
    """Các tùy chọn ảnh hưởng tới kết quả xử lý (max_rows chỉ ảnh hưởng lúc in)."""
    return [options.include_formulas, options.include_hidden, options.min_blank_rows]


@dataclass
class TableInfo:
    """Một bảng đã xuất: vùng, tên bảng, số dòng dữ liệu (không tính dòng tổng)."""

    ref: str
    title: str | None
    rows: int


@dataclass
class SheetState:
    hash: str
    hidden: bool
    tables: list[TableInfo] = field(default_factory=list)
    # Địa chỉ A1 -> giá trị dạng chữ
    cells: dict[str, str] = field(default_factory=dict)


@dataclass
class SyncState:
    version: str
    options: list[Any]
    source: str
    updated: str
    sheets: dict[str, SheetState] = field(default_factory=dict)

    def to_json(self) -> dict[str, Any]:
        return {
            "format": STATE_FORMAT,
            "version": self.version,
            "options": self.options,
            "source": self.source,
            "updated": self.updated,
            "sheets": {
                name: {
                    "hash": s.hash,
                    "hidden": s.hidden,
                    "tables": [
                        {"ref": t.ref, "title": t.title, "rows": t.rows}
                        for t in s.tables
                    ],
                    "cells": s.cells,
                }
                for name, s in self.sheets.items()
            },
        }

    @classmethod
    def from_json(cls, data: dict[str, Any]) -> SyncState:
        if data.get("format") != STATE_FORMAT:
            raise ValueError("format")
        sheets = {
            str(name): SheetState(
                hash=str(s["hash"]),
                hidden=bool(s.get("hidden", False)),
                tables=[
                    TableInfo(
                        ref=str(t["ref"]), title=t.get("title"), rows=int(t["rows"])
                    )
                    for t in s.get("tables", [])
                ],
                cells={str(k): str(v) for k, v in s.get("cells", {}).items()},
            )
            for name, s in data["sheets"].items()
        }
        return cls(
            version=str(data["version"]),
            options=list(data["options"]),
            source=str(data.get("source", "")),
            updated=str(data.get("updated", "")),
            sheets=sheets,
        )


def build_state(
    wb: Workbook,
    doc: Document,
    options: ConvertOptions,
    hashes: dict[str, str] | None = None,
) -> SyncState:
    """Trạng thái hiện tại của file (hash dùng lại nếu đã tính)."""
    exported = {s.name: s for s in doc.sheets}
    sheets: dict[str, SheetState] = {}
    for sheet in wb.sheets:
        sheet_doc = exported.get(sheet.name)
        tables = []
        if sheet_doc is not None:
            tables = [
                TableInfo(
                    ref=t.region.ref,
                    title=t.title,
                    rows=len(t.rows) - len(t.total_indices),
                )
                for t in sheet_doc.tables
            ]
        sheets[sheet.name] = SheetState(
            hash=(hashes or {}).get(sheet.name) or sheet_hash(sheet),
            hidden=sheet.hidden,
            tables=tables,
            cells=sheet_snapshot(sheet),
        )
    return SyncState(
        version=excel2md_version(),
        options=options_list(options),
        source=wb.path.name,
        updated=doc.updated.isoformat(),
        sheets=sheets,
    )


def load_state(path: Path) -> SyncState | None:
    """Đọc file trạng thái; không có hoặc hỏng thì None (coi như chưa có mốc so sánh)."""
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return SyncState.from_json(data)
    except FileNotFoundError:
        return None
    except (OSError, ValueError, KeyError, TypeError):
        logger.warning("File trạng thái %s hỏng, bỏ qua.", path.name)
        return None


def save_state(path: Path, state: SyncState) -> None:
    """Ghi file trạng thái (ghi file tạm rồi đổi tên để không để lại file ghi dở)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    ignore = path.parent / ".gitignore"
    if not ignore.exists():
        try:
            ignore.write_text(STATE_GITIGNORE, encoding="utf-8", newline="\n")
        except OSError:
            logger.debug("Không ghi được %s", ignore, exc_info=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(
        json.dumps(state.to_json(), ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )
    os.replace(tmp, path)
