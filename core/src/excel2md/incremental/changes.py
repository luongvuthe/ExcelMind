"""Tóm tắt thay đổi giữa hai lần đồng bộ và nhật ký <tên>.changelog.md (P10)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

from .state import SheetState, SyncState, TableInfo

CHANGELOG_SUFFIX = ".changelog.md"

# Mốc so sánh: previous = có trạng thái lần trước dùng được; none = lần đầu;
# version / options = trạng thái cũ khác phiên bản excel2md / tùy chọn -> xử lý lại toàn bộ
BASELINE_PREVIOUS = "previous"
BASELINE_NONE = "none"
BASELINE_VERSION = "version"
BASELINE_OPTIONS = "options"


def changelog_path(markdown_path: Path) -> Path:
    """<tên file .md bỏ đuôi>.changelog.md cạnh file .md."""
    return markdown_path.with_name(markdown_path.stem + CHANGELOG_SUFFIX)


def baseline_of(old: SyncState | None, new: SyncState) -> str:
    if old is None:
        return BASELINE_NONE
    if old.version != new.version:
        return BASELINE_VERSION
    if old.options != new.options:
        return BASELINE_OPTIONS
    return BASELINE_PREVIOUS


def changed_cells(old: dict[str, str], new: dict[str, str]) -> int:
    """Số ô có giá trị khác nhau (kể cả ô mới có dữ liệu hoặc bị xóa trắng)."""
    return sum(1 for ref in old.keys() | new.keys() if old.get(ref) != new.get(ref))


def _table_change(
    index: int, before: TableInfo | None, after: TableInfo | None
) -> dict[str, Any] | None:
    rows_before = before.rows if before else None
    rows_after = after.rows if after else None
    if before is not None and after is not None and rows_before == rows_after:
        return None
    info = after or before
    assert info is not None
    delta = (rows_after or 0) - (rows_before or 0)
    return {
        "table": index,
        "ref": info.ref,
        "title": info.title,
        "rows_before": rows_before,
        "rows_after": rows_after,
        "rows_added": max(delta, 0),
        "rows_removed": max(-delta, 0),
    }


def _sheet_change(name: str, old: SheetState, new: SheetState) -> dict[str, Any]:
    tables = []
    for i in range(max(len(old.tables), len(new.tables))):
        before = old.tables[i] if i < len(old.tables) else None
        after = new.tables[i] if i < len(new.tables) else None
        change = _table_change(i + 1, before, after)
        if change is not None:
            tables.append(change)
    return {
        "name": name,
        "hidden_before": old.hidden,
        "hidden": new.hidden,
        "n_tables": max(len(old.tables), len(new.tables)),
        "cells_changed": changed_cells(old.cells, new.cells),
        "rows_added": sum(t["rows_added"] for t in tables),
        "rows_removed": sum(t["rows_removed"] for t in tables),
        "tables": tables,
    }


def diff_states(old: SyncState | None, new: SyncState) -> dict[str, Any]:
    """Tóm tắt thay đổi (JSON) của `new` so với `old`; có thêm `summary` là các dòng tiếng Việt."""
    baseline = baseline_of(old, new)
    changes: dict[str, Any] = {
        "baseline": baseline,
        "has_changes": False,
        "added_sheets": [],
        "removed_sheets": [],
        "changed_sheets": [],
        "unchanged_sheets": [],
    }
    if baseline == BASELINE_PREVIOUS:
        assert old is not None
        for name, sheet in new.sheets.items():
            before = old.sheets.get(name)
            if before is None:
                changes["added_sheets"].append(name)
            elif before.hash == sheet.hash:
                changes["unchanged_sheets"].append(name)
            else:
                changes["changed_sheets"].append(_sheet_change(name, before, sheet))
        changes["removed_sheets"] = [n for n in old.sheets if n not in new.sheets]
        changes["has_changes"] = bool(
            changes["added_sheets"]
            or changes["removed_sheets"]
            or changes["changed_sheets"]
        )
    elif baseline in (BASELINE_VERSION, BASELINE_OPTIONS):
        # Không so được từng sheet: coi như mọi thứ có thể đã đổi
        changes["has_changes"] = True
    changes["summary"] = describe_changes(changes, old, new)
    return changes


def _rows_phrase(added: int, removed: int) -> list[str]:
    parts = []
    if added:
        parts.append(f"thêm {added} dòng")
    if removed:
        parts.append(f"bớt {removed} dòng")
    return parts


def _describe_sheet(change: dict[str, Any]) -> str:
    parts: list[str] = []
    if change["hidden"] != change["hidden_before"]:
        parts.append("ẩn sheet" if change["hidden"] else "bỏ ẩn sheet")
    many = change["n_tables"] > 1
    for t in change["tables"]:
        prefix = f"Bảng {t['table']}: " if many else ""
        if t["rows_before"] is None:
            phrase = [f"bảng mới ({t['rows_after']} dòng)"]
        elif t["rows_after"] is None:
            phrase = ["xóa bảng"]
        else:
            phrase = _rows_phrase(t["rows_added"], t["rows_removed"])
        parts.append(prefix + ", ".join(phrase))
    if change["cells_changed"]:
        parts.append(f"{change['cells_changed']} ô đổi giá trị")
    if not parts:
        parts.append("đổi định dạng hoặc công thức")
    return f"Sheet {change['name']}, " + ", ".join(parts)


def describe_changes(
    changes: dict[str, Any], old: SyncState | None, new: SyncState
) -> list[str]:
    """Các dòng tiếng Việt cho nhật ký và thông báo, ví dụ "Sheet Doanh thu, thêm 3 dòng"."""
    baseline = changes["baseline"]
    if baseline == BASELINE_NONE:
        return [f"Lần đồng bộ đầu tiên ({len(new.sheets)} sheet)."]
    if baseline == BASELINE_VERSION:
        assert old is not None
        return [
            f"Xử lý lại toàn bộ do đổi phiên bản excel2md ({old.version} → {new.version})."
        ]
    if baseline == BASELINE_OPTIONS:
        return ["Xử lý lại toàn bộ do đổi tùy chọn chuyển đổi."]
    lines = [f"Thêm sheet {n}" for n in changes["added_sheets"]]
    lines += [f"Xóa sheet {n}" for n in changes["removed_sheets"]]
    lines += [_describe_sheet(c) for c in changes["changed_sheets"]]
    return lines or ["Không có thay đổi."]


def append_changelog(
    path: Path, source_name: str, lines: list[str], when: dt.datetime | None = None
) -> None:
    """Thêm một mục vào đầu nhật ký (mới nhất ở trên); file chưa có thì tạo kèm tiêu đề."""
    when = when or dt.datetime.now().astimezone()
    entry = f"## {when.strftime('%Y-%m-%d %H:%M:%S')}\n" + "".join(
        f"- {line}\n" for line in lines
    )
    try:
        text = path.read_text(encoding="utf-8")
    except FileNotFoundError:
        text = ""
    if not text.strip():
        text = f"# Nhật ký thay đổi: {source_name}\n\n"
    idx = text.find("\n## ")
    if idx == -1:
        head, rest = text.rstrip("\n") + "\n\n", ""
    else:
        head, rest = text[: idx + 1], text[idx + 1 :]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(head + entry + "\n" + rest, encoding="utf-8", newline="\n")
