"""Test theo dõi file, cập nhật từng phần (P10): hash sheet, tóm tắt thay đổi, cache bộ nhớ chỉ
xử lý lại sheet đổi, file trạng thái, nhật ký, method convert incremental.

File mẫu luôn được chép sang tmp_path rồi sửa bằng openpyxl; KHÔNG sửa file trong tests/fixtures.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import shutil
from pathlib import Path

import openpyxl
import pytest
from test_server import Client

from excel2md.export import ConvertOptions
from excel2md.incremental import (
    BASELINE_NONE,
    BASELINE_OPTIONS,
    BASELINE_PREVIOUS,
    BASELINE_VERSION,
    append_changelog,
    build_state,
    changelog_path,
    diff_states,
    load_state,
    save_state,
    sheet_hash,
    state_path,
    value_text,
    workbook_hashes,
)
from excel2md.pipeline import build_document
from excel2md.reader import read_workbook
from excel2md.server import DocumentCache

FIXTURES = Path(__file__).parent / "fixtures"
S1, S2, HIDDEN = "Lớp CNTT1", "Lớp CNTT2", "Ghi chú nội bộ"


@pytest.fixture
def book(tmp_path: Path) -> Path:
    """Bản chép của multi_sheet.xlsx (2 sheet hiện + 1 sheet ẩn)."""
    dst = tmp_path / "multi_sheet.xlsx"
    shutil.copyfile(FIXTURES / "multi_sheet.xlsx", dst)
    return dst


def edit(path: Path, func) -> None:
    """Sửa file bằng openpyxl rồi đẩy mtime về sau để cache nhận ra file đổi."""
    wb = openpyxl.load_workbook(path)
    func(wb)
    wb.save(path)
    st = path.stat()
    os.utime(path, ns=(st.st_atime_ns, st.st_mtime_ns + 5_000_000_000))


def add_rows(name: str, n: int):
    def run(wb: openpyxl.Workbook) -> None:
        ws = wb[name]
        for i in range(n):
            ws.append([100 + i, f"Sinh viên mới {i}", 6.5])

    return run


def set_cell(name: str, ref: str, value) -> object:
    def run(wb: openpyxl.Workbook) -> None:
        wb[name][ref] = value

    return run


# ------------------------------------------------------------ hash


def test_value_text() -> None:
    assert value_text(None) == ""
    assert value_text(True) == "TRUE"
    assert value_text(5.0) == "5"
    assert value_text(7.25) == "7.25"
    assert value_text(dt.datetime(2026, 12, 8, 9, 30)) == "2026-12-08T09:30:00"
    assert value_text("Hà Nội") == "Hà Nội"


def test_sheet_hash_stable_and_sensitive(book: Path) -> None:
    before = workbook_hashes(read_workbook(book))
    assert list(before) == [S1, S2, HIDDEN]
    assert len(set(before.values())) == 3
    # Đọc lại / lưu lại không đổi nội dung -> hash không đổi
    edit(book, lambda wb: None)
    assert workbook_hashes(read_workbook(book)) == before

    cases = {
        "giá trị": set_cell(S1, "C2", 9.0),
        "công thức": set_cell(S1, "D2", "=C2*2"),
        "định dạng số": lambda wb: setattr(wb[S1]["C3"], "number_format", "0.00"),
        "ô gộp": lambda wb: wb[S1].merge_cells("A1:B1"),
        "trạng thái ẩn": lambda wb: setattr(wb[HIDDEN], "sheet_state", "visible"),
    }
    for label, change in cases.items():
        shutil.copyfile(FIXTURES / "multi_sheet.xlsx", book)
        edit(book, change)
        after = workbook_hashes(read_workbook(book))
        target = HIDDEN if label == "trạng thái ẩn" else S1
        assert after[target] != before[target], label
        others = {k: v for k, v in after.items() if k != target}
        assert others == {k: before[k] for k in others}, label


def test_sheet_hash_includes_name(book: Path) -> None:
    wb = read_workbook(book)
    sheet = wb.sheets[0]
    h = sheet_hash(sheet)
    sheet.name = "Tên khác"
    assert sheet_hash(sheet) != h


# ------------------------------------------------------------ tóm tắt thay đổi


def _state(path: Path, options: ConvertOptions | None = None):
    options = options or ConvertOptions()
    wb = read_workbook(path)
    return build_state(wb, build_document(wb, options), options)


def test_build_state_counts_data_rows_and_snapshot(book: Path) -> None:
    state = _state(book)
    assert list(state.sheets) == [S1, S2, HIDDEN]
    s1 = state.sheets[S1]
    assert [(t.ref, t.rows) for t in s1.tables] == [("A1:C4", 3)]
    assert s1.cells["B2"] == "Nguyễn Văn An" and s1.cells["C2"] == "8.25"
    # Sheet ẩn không xuất: vẫn có hash + bản chụp, không có bảng
    assert state.sheets[HIDDEN].hidden and state.sheets[HIDDEN].tables == []


def test_build_state_excludes_total_rows(tmp_path: Path) -> None:
    src = tmp_path / "totals.xlsx"
    shutil.copyfile(FIXTURES / "totals.xlsx", src)
    state = _state(src)
    # totals.xlsx: 5 dòng trong bảng, 1 là dòng tổng
    assert state.sheets["Lương tháng 11"].tables[0].rows == 4


def test_diff_rows_cells_sheets(book: Path) -> None:
    old = _state(book)

    def change(wb: openpyxl.Workbook) -> None:
        add_rows(S1, 3)(wb)
        wb[S2]["C2"] = 1.0
        wb[S2]["B3"] = "Tên đã sửa"
        del wb[HIDDEN]
        wb.create_sheet("Sheet mới").append(["A", "B"])

    edit(book, change)
    changes = diff_states(old, _state(book))
    assert changes["baseline"] == BASELINE_PREVIOUS and changes["has_changes"]
    assert changes["added_sheets"] == ["Sheet mới"]
    assert changes["removed_sheets"] == [HIDDEN]
    assert changes["unchanged_sheets"] == []
    by_name = {c["name"]: c for c in changes["changed_sheets"]}
    c1 = by_name[S1]
    assert c1["rows_added"] == 3 and c1["rows_removed"] == 0
    assert c1["cells_changed"] == 9  # 3 dòng mới x 3 ô
    assert c1["tables"][0]["rows_before"] == 3 and c1["tables"][0]["rows_after"] == 6
    c2 = by_name[S2]
    assert c2["cells_changed"] == 2 and c2["tables"] == []
    assert changes["summary"] == [
        "Thêm sheet Sheet mới",
        f"Xóa sheet {HIDDEN}",
        f"Sheet {S1}, thêm 3 dòng, 9 ô đổi giá trị",
        f"Sheet {S2}, 2 ô đổi giá trị",
    ]
    json.dumps(changes)  # gửi được qua JSON-RPC


def test_diff_removed_rows_and_format_only(book: Path) -> None:
    old = _state(book)

    def change(wb: openpyxl.Workbook) -> None:
        wb[S1].delete_rows(4)
        wb[S2]["C3"].number_format = "0.000"

    edit(book, change)
    changes = diff_states(old, _state(book))
    by_name = {c["name"]: c for c in changes["changed_sheets"]}
    assert by_name[S1]["rows_removed"] == 1
    assert changes["summary"] == [
        f"Sheet {S1}, bớt 1 dòng, 3 ô đổi giá trị",
        f"Sheet {S2}, đổi định dạng hoặc công thức",
    ]


def test_diff_no_change(book: Path) -> None:
    old = _state(book)
    edit(book, lambda wb: None)
    changes = diff_states(old, _state(book))
    assert not changes["has_changes"]
    assert changes["unchanged_sheets"] == [S1, S2, HIDDEN]
    assert changes["summary"] == ["Không có thay đổi."]


def test_diff_baselines(book: Path) -> None:
    new = _state(book)
    first = diff_states(None, new)
    assert first["baseline"] == BASELINE_NONE and not first["has_changes"]
    assert first["summary"] == ["Lần đồng bộ đầu tiên (3 sheet)."]

    old = _state(book)
    old.version = "0.0.1"
    by_version = diff_states(old, new)
    assert by_version["baseline"] == BASELINE_VERSION and by_version["has_changes"]
    assert "phiên bản" in by_version["summary"][0]

    other = _state(book, ConvertOptions(include_hidden=True))
    by_options = diff_states(other, new)
    assert by_options["baseline"] == BASELINE_OPTIONS and by_options["has_changes"]


# ------------------------------------------------------------ file trạng thái, nhật ký


def test_state_roundtrip_and_corrupt(book: Path, tmp_path: Path) -> None:
    state = _state(book)
    path = state_path(book, tmp_path / "out" / "multi_sheet.md")
    assert path == tmp_path / "out" / ".excel2md" / "multi_sheet.xlsx.cache.json"
    save_state(path, state)
    loaded = load_state(path)
    assert loaded == state
    assert not list(path.parent.glob("*.tmp"))

    assert load_state(tmp_path / "khong_co.json") is None
    path.write_text("{hỏng", encoding="utf-8")
    assert load_state(path) is None


def test_state_dir_gets_gitignore(book: Path, tmp_path: Path) -> None:
    path = state_path(book, tmp_path / "multi_sheet.md")
    save_state(path, _state(book))
    ignore = path.parent / ".gitignore"
    assert ignore.read_text(encoding="utf-8").splitlines()[-1] == "*"
    # .gitignore người dùng đã sửa thì giữ nguyên
    ignore.write_text("*.json\n", encoding="utf-8")
    save_state(path, _state(book))
    assert ignore.read_text(encoding="utf-8") == "*.json\n"


def test_changelog_newest_first(tmp_path: Path) -> None:
    md = tmp_path / "bao_cao.md"
    log = changelog_path(md)
    assert log == tmp_path / "bao_cao.changelog.md"
    append_changelog(log, "bao_cao.xlsx", ["Lần 1"], dt.datetime(2026, 12, 8, 9, 0))
    append_changelog(
        log, "bao_cao.xlsx", ["Lần 2a", "Lần 2b"], dt.datetime(2026, 12, 8, 10, 0)
    )
    text = log.read_text(encoding="utf-8")
    assert text.startswith(
        "# Nhật ký thay đổi: bao_cao.xlsx\n\n## 2026-12-08 10:00:00\n"
    )
    assert (
        text.index("Lần 2b")
        < text.index("## 2026-12-08 09:00:00")
        < text.index("Lần 1")
    )
    assert text.count("# Nhật ký") == 1


# ------------------------------------------------------------ cache bộ nhớ


def test_cache_rebuilds_only_changed_sheets(book: Path) -> None:
    cache = DocumentCache()
    first = cache.load(book)
    assert first.rebuilt == [S1, S2] and cache.sheet_builds == 2
    old_s2 = first.document.sheets[1]

    edit(book, add_rows(S1, 2))
    second = cache.load(book)
    assert not second.cached and cache.reads == 2
    assert second.rebuilt == [S1] and cache.sheet_builds == 3
    # Sheet không đổi: dùng lại nguyên SheetDoc cũ
    assert second.document.sheets[1] is old_s2
    assert len(second.document.sheets[0].tables[0].rows) == 5
    assert second.document.warnings == first.document.warnings

    # Gọi lại không đổi file: lấy nguyên từ cache
    third = cache.load(book)
    assert third.cached and third.document is second.document and third.rebuilt == []

    # Sửa sheet ẩn: không sheet xuất nào phải xử lý lại
    edit(book, set_cell(HIDDEN, "B2", "Người khác"))
    fourth = cache.load(book)
    assert fourth.rebuilt == [] and cache.sheet_builds == 3
    assert fourth.document.sheets[0] is second.document.sheets[0]


def test_cache_incremental_matches_full_build(book: Path) -> None:
    cache = DocumentCache()
    cache.load(book)
    edit(book, add_rows(S2, 4))
    doc = cache.load(book).document
    full = build_document(read_workbook(book))
    assert [len(s.tables[0].rows) for s in doc.sheets] == [
        len(s.tables[0].rows) for s in full.sheets
    ]


def test_cache_options_keep_separate_documents(book: Path) -> None:
    cache = DocumentCache()
    cache.load(book)
    with_hidden = ConvertOptions(include_hidden=True)
    cache.load(book, with_hidden)
    assert cache.sheet_builds == 5
    edit(book, set_cell(S2, "C2", 1.0))
    assert cache.load(book).rebuilt == [S2]
    assert cache.load(book, with_hidden).rebuilt == [S2]


# ------------------------------------------------------------ method convert incremental


@pytest.fixture
def client() -> Client:
    c = Client()
    yield c
    c.server.join()


def test_convert_incremental_rpc(client: Client, book: Path, tmp_path: Path) -> None:
    out = tmp_path / "out"
    params = {"path": str(book), "out": str(out), "incremental": True}
    r1 = client.request("convert", params)["result"]
    md = Path(r1["markdown_path"])
    assert r1["changes"]["baseline"] == "none" and not r1["changes"]["has_changes"]
    assert r1["rebuilt_sheets"] == [S1, S2]
    assert (out / ".excel2md" / "multi_sheet.xlsx.cache.json").is_file()
    log = out / "multi_sheet.changelog.md"
    assert Path(r1["changelog_path"]) == log.resolve()
    assert "Lần đồng bộ đầu tiên" in log.read_text(encoding="utf-8")
    assert client.sink.notifications("document/changed") == []

    edit(book, add_rows(S1, 3))
    r2 = client.request("convert", params)["result"]
    changes = r2["changes"]
    assert r2["rebuilt_sheets"] == [S1] and changes["has_changes"]
    assert changes["summary"] == [f"Sheet {S1}, thêm 3 dòng, 9 ô đổi giá trị"]
    assert "Sinh viên mới 2" in md.read_text(encoding="utf-8")
    [note] = client.sink.notifications("document/changed")
    assert note["params"]["path"] == str(book.resolve())
    assert note["params"]["changes"] == changes
    text = log.read_text(encoding="utf-8")
    assert text.index("thêm 3 dòng") < text.index("Lần đồng bộ đầu tiên")

    # Lưu lại không đổi nội dung: không có thay đổi, không thông báo, nhật ký giữ nguyên
    edit(book, lambda wb: None)
    r3 = client.request("convert", params)["result"]
    assert not r3["changes"]["has_changes"] and r3["rebuilt_sheets"] == []
    assert len(client.sink.notifications("document/changed")) == 1
    assert log.read_text(encoding="utf-8") == text


def test_convert_without_incremental_writes_baseline(
    client: Client, book: Path, tmp_path: Path
) -> None:
    out = tmp_path / "out"
    r1 = client.request("convert", {"path": str(book), "out": str(out)})["result"]
    assert "changes" not in r1
    assert (out / ".excel2md" / "multi_sheet.xlsx.cache.json").is_file()
    assert not (out / "multi_sheet.changelog.md").exists()

    edit(book, set_cell(S2, "B2", "Tên mới"))
    params = {"path": str(book), "out": str(out), "incremental": True}
    r2 = client.request("convert", params)["result"]
    assert r2["changes"]["summary"] == [f"Sheet {S2}, 1 ô đổi giá trị"]


def test_convert_incremental_server_restart_uses_disk_state(
    book: Path, tmp_path: Path
) -> None:
    """Máy chủ mới (bộ nhớ trống) vẫn tóm tắt được thay đổi nhờ file trạng thái trên đĩa."""
    params = {"path": str(book), "out": str(tmp_path / "out"), "incremental": True}
    a = Client()
    a.request("convert", params)
    a.server.join()
    edit(book, add_rows(S2, 1))
    b = Client()
    r = b.request("convert", params)["result"]
    b.server.join()
    assert r["rebuilt_sheets"] == [S1, S2]  # bộ nhớ trống: xử lý lại toàn bộ
    assert r["changes"]["summary"] == [f"Sheet {S2}, thêm 1 dòng, 3 ô đổi giá trị"]


def test_convert_incremental_version_change(
    client: Client, book: Path, tmp_path: Path
) -> None:
    out = tmp_path / "out"
    params = {"path": str(book), "out": str(out), "incremental": True}
    client.request("convert", params)
    path = out / ".excel2md" / "multi_sheet.xlsx.cache.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    data["version"] = "0.0.0-cu"
    path.write_text(json.dumps(data), encoding="utf-8")
    r = client.request("convert", params)["result"]
    assert r["changes"]["baseline"] == "version" and r["changes"]["has_changes"]
    assert len(client.sink.notifications("document/changed")) == 1
    assert json.loads(path.read_text(encoding="utf-8"))["version"] != "0.0.0-cu"


def test_convert_incremental_param_type(client: Client, book: Path) -> None:
    r = client.request("convert", {"path": str(book), "incremental": "có"})
    assert r["error"]["code"] == -32602
