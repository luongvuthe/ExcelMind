"""Theo dõi file, cập nhật từng phần (P10): hash từng sheet, trạng thái đồng bộ trên đĩa,
tóm tắt thay đổi và nhật ký thay đổi."""

from __future__ import annotations

from .changes import (
    BASELINE_NONE,
    BASELINE_OPTIONS,
    BASELINE_PREVIOUS,
    BASELINE_VERSION,
    append_changelog,
    changed_cells,
    changelog_path,
    describe_changes,
    diff_states,
)
from .hashing import sheet_hash, sheet_snapshot, value_text, workbook_hashes
from .state import (
    STATE_DIR,
    SheetState,
    SyncState,
    TableInfo,
    build_state,
    excel2md_version,
    load_state,
    save_state,
    state_path,
)

__all__ = [
    "BASELINE_NONE",
    "BASELINE_OPTIONS",
    "BASELINE_PREVIOUS",
    "BASELINE_VERSION",
    "STATE_DIR",
    "SheetState",
    "SyncState",
    "TableInfo",
    "append_changelog",
    "build_state",
    "changed_cells",
    "changelog_path",
    "describe_changes",
    "diff_states",
    "excel2md_version",
    "load_state",
    "save_state",
    "sheet_hash",
    "sheet_snapshot",
    "state_path",
    "value_text",
    "workbook_hashes",
]
