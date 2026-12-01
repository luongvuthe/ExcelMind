"""Dựng ngữ cảnh (Markdown) gửi AI từ Document, giữ trong ngân sách token.

- Toàn bộ Markdown vừa ngân sách: gửi hết.
- Không vừa: giữ front matter, mô tả và phần Cấu trúc của MỌI bảng; chỉ thêm dữ liệu cho các
  bảng có tên bảng/tên cột/giá trị khớp từ khóa trong câu hỏi, bảng khớp nhiều hơn được ưu
  tiên. Bảng khớp mà dữ liệu đầy đủ không vừa thì chỉ gửi các dòng khớp từ khóa (và dòng tổng).
  Bảng không được gửi dữ liệu có ghi chú rõ để AI báo người dùng.
"""

from __future__ import annotations

import itertools
import re
import unicodedata
from collections.abc import Callable
from dataclasses import dataclass, field

from excel2md.detect import Region
from excel2md.export import DEFAULT_MAX_ROWS, Document, format_value, render_markdown
from excel2md.export.markdown import (
    data_lines,
    data_summary,
    description_lines,
    front_matter,
    shown_indices,
    stats_lines,
    structure_lines,
)
from excel2md.export.models import SheetDoc
from excel2md.transform import CleanTable

from .config import DEFAULT_TOKEN_BUDGET, import_litellm

TokenCounter = Callable[[str], int]

# Điểm khớp: mỗi từ khóa xuất hiện trong tên bảng/tên cột, và trong giá trị ô
HEADER_MATCH_SCORE = 3
VALUE_MATCH_SCORE = 1
# Từ khóa chữ phải dài ít nhất từng này ký tự; từ khóa toàn số phải dài ít nhất MIN_NUMBER_LEN
MIN_WORD_LEN = 2
MIN_NUMBER_LEN = 3
# Từ dừng (đã bỏ dấu, viết thường): không dùng để chọn bảng
_STOPWORDS_TEXT = """
    la cua va co bao nhieu nao gi the nhung cac mot trong cho toi hay duoc khong ai voi tu
    den bang tong so nguoi o tai thi ma neu nay kia do day ra vao len xuong
    nhat hon bi da dang se can phai lam sao vi sao khi nao moi tat ca hai ba bon
    liet cho biet tim xem hoi tra loi danh sach gia tri dong cot sheet file excel
    what how many much which who the of in and or is are total sum list show
"""
STOPWORDS = frozenset(_STOPWORDS_TEXT.split())
# Ghi chú cho AI khi ngữ cảnh bị cắt bớt
OMITTED_NOTE = (
    "_(Dữ liệu của bảng này KHÔNG được gửi vì file vượt ngân sách token và bảng không khớp "
    "từ khóa câu hỏi; chỉ có phần Cấu trúc ở trên.)_"
)
NO_ROOM_NOTE = (
    "_(Bảng này khớp từ khóa câu hỏi nhưng dữ liệu KHÔNG được gửi vì không còn đủ ngân sách "
    "token; chỉ có phần Cấu trúc ở trên.)_"
)
PARTIAL_NOTE = (
    "_(Chỉ gửi các dòng khớp từ khóa câu hỏi và dòng tổng vì file vượt ngân sách token; "
    "các dòng khác bị lược, đánh dấu bằng dòng …)_"
)


@dataclass
class Context:
    """Ngữ cảnh đã dựng: chuỗi Markdown gửi AI và thông tin về phần bị lược."""

    text: str
    tokens: int
    # True khi không gửi được toàn bộ Markdown (vượt ngân sách)
    truncated: bool = False
    keywords: list[str] = field(default_factory=list)
    # Nhãn "Sheet / Bảng n" theo mức dữ liệu được gửi (chỉ dùng khi truncated)
    full_tables: list[str] = field(default_factory=list)
    partial_tables: list[str] = field(default_factory=list)
    omitted_tables: list[str] = field(default_factory=list)


# ------------------------------------------------------------------ từ khóa


def normalize(text: str) -> str:
    """Bỏ dấu tiếng Việt, đ -> d, viết thường."""
    text = unicodedata.normalize(
        "NFD", text.lower().replace("đ", "d").replace("Đ", "d")
    )
    return "".join(ch for ch in text if not unicodedata.combining(ch))


def words(text: str) -> list[str]:
    return re.findall(r"\w+", normalize(text))


def _is_keyword(word: str) -> bool:
    if word in STOPWORDS:
        return False
    if word.isdigit():
        return len(word) >= MIN_NUMBER_LEN
    return len(word) >= MIN_WORD_LEN


def extract_keywords(question: str) -> list[str]:
    """Từ khóa của câu hỏi: từ đơn (bỏ từ dừng) và cặp hai từ liền nhau.

    Tiếng Việt có nhiều từ hai âm tiết ("phụ cấp", "họ tên") nên cặp từ giúp khớp chính xác
    hơn; cặp chỉ được lấy khi cả hai từ không phải từ dừng.
    """
    ws = words(question)
    result: list[str] = []
    for w in ws:
        if _is_keyword(w) and w not in result:
            result.append(w)
    for a, b in itertools.pairwise(ws):
        pair = f"{a} {b}"
        if a not in STOPWORDS and b not in STOPWORDS and pair not in result:
            result.append(pair)
    return result


def _matched(keywords: list[str], text: str) -> set[str]:
    """Các từ khóa có mặt trong text, so theo nguyên từ (không khớp "an" trong "lan")."""
    joined = " " + " ".join(words(text)) + " "
    return {k for k in keywords if f" {k} " in joined}


def row_text(table: CleanTable, index: int) -> str:
    return " ".join(
        format_value(v, c.kind)
        for v, c in zip(table.rows[index], table.columns, strict=True)
    )


def matching_rows(table: CleanTable, keywords: list[str]) -> list[int]:
    return [i for i in range(len(table.rows)) if _matched(keywords, row_text(table, i))]


def table_score(table: CleanTable, keywords: list[str]) -> int:
    """Điểm khớp của bảng: từ khóa khớp tên bảng/tên cột được điểm cao hơn khớp giá trị."""
    if not keywords:
        return 0
    header = " ".join([table.title or "", *table.column_names])
    in_header = _matched(keywords, header)
    in_values: set[str] = set()
    rest = [k for k in keywords if k not in in_header]
    for i in range(len(table.rows)):
        if not rest:
            break
        found = _matched(rest, row_text(table, i))
        in_values |= found
        rest = [k for k in rest if k not in found]
    return HEADER_MATCH_SCORE * len(in_header) + VALUE_MATCH_SCORE * len(in_values)


# ---------------------------------------------------------------- dựng ngữ cảnh


def make_token_counter(model: str) -> TokenCounter:
    """Hàm đếm token theo model, dùng litellm.token_counter (import muộn vì chậm)."""
    litellm = import_litellm()

    def count(text: str) -> int:
        return int(litellm.token_counter(model=model, text=text))

    return count


@dataclass
class _TableSlot:
    sheet: SheetDoc
    table: CleanTable
    number: int
    label: str
    score: int = 0
    # None: chưa có dữ liệu; danh sách dòng: các dòng được gửi
    data: list[str] | None = None
    status: str = "omitted"  # full | partial | omitted


def _ordered_blocks(sheet: SheetDoc) -> list[Region | CleanTable]:
    """Mô tả và bảng theo vị trí trên sheet, giống thứ tự trong render_markdown."""
    blocks: list[tuple[int, int, int, Region | CleanTable]] = [
        (r.min_row, r.min_col, 0, r) for r in sheet.descriptions
    ]
    blocks += [(t.region.min_row, t.region.min_col, 1, t) for t in sheet.tables]
    blocks.sort(key=lambda b: (b[0], b[1], b[2]))
    return [b[-1] for b in blocks]


def _full_data(slot: _TableSlot, max_rows: int) -> list[str]:
    table = slot.table
    shown = shown_indices(table, max_rows)
    lines = [data_summary(table, shown), ""]
    lines += data_lines(table, shown, slot.sheet.formulas)
    if shown is not None:
        lines += ["", *stats_lines(table)]
    return lines


def _partial_data(slot: _TableSlot, keywords: list[str]) -> list[str] | None:
    table = slot.table
    rows = set(matching_rows(table, keywords)) | set(table.total_indices)
    if not rows:
        return None
    shown = sorted(rows)
    lines = [data_summary(table, None), PARTIAL_NOTE, ""]
    lines += data_lines(table, shown, slot.sheet.formulas)
    if any(c.stats is not None and c.stats.count for c in table.columns):
        lines += ["", *stats_lines(table)]
    return lines


def _table_head(slot: _TableSlot) -> list[str]:
    table = slot.table
    title = ""
    if table.title:
        title = ": " + " / ".join(
            ln.strip() for ln in table.title.splitlines() if ln.strip()
        )
    return [f"## Bảng {slot.number}{title} (vùng {table.region.ref})", ""] + (
        structure_lines(table)
    )


def _assemble(doc: Document, slots: dict[int, _TableSlot], note: list[str]) -> str:
    lines = front_matter(doc)
    if note:
        lines += ["", *note]
    for sheet in doc.sheets:
        lines += ["", f"# Sheet: {sheet.name}"]
        if sheet.hidden:
            lines += ["", "_(Sheet này đang bị ẩn trong Excel.)_"]
        if sheet.is_empty:
            lines += ["", "_(Sheet trống.)_"]
            continue
        for block in _ordered_blocks(sheet):
            if isinstance(block, Region):
                desc = description_lines(block)
                if desc:
                    lines += ["", *desc]
                continue
            slot = slots[id(block)]
            lines += ["", *_table_head(slot), ""]
            if slot.data is not None:
                lines += slot.data
            else:
                note = NO_ROOM_NOTE if slot.score > 0 else OMITTED_NOTE
                lines += [data_summary(slot.table, None), "", note]
    return "\n".join(lines) + "\n"


def _budget_note(budget: int, slots: list[_TableSlot]) -> list[str]:
    omitted = [s.label for s in slots if s.status == "omitted"]
    partial = [s.label for s in slots if s.status == "partial"]
    note = [
        (
            f"> Ghi chú của ExcelMind: file quá dài so với ngân sách {budget} token nên "
            "ngữ cảnh đã bị rút gọn. Phần Cấu trúc của mọi bảng được giữ; dữ liệu chỉ gửi "
            "cho các bảng khớp từ khóa câu hỏi."
        )
    ]
    if partial:
        note.append(f"> Bảng chỉ gửi một phần dữ liệu: {'; '.join(partial)}.")
    if omitted:
        note.append(f"> Bảng không gửi dữ liệu: {'; '.join(omitted)}.")
    return note


def build_context(
    document: Document,
    question: str,
    count_tokens: TokenCounter,
    token_budget: int = DEFAULT_TOKEN_BUDGET,
    max_rows: int = DEFAULT_MAX_ROWS,
) -> Context:
    """Dựng ngữ cảnh cho câu hỏi; count_tokens đếm token của một chuỗi theo model."""
    full = render_markdown(document, max_rows=max_rows)
    tokens = count_tokens(full)
    keywords = extract_keywords(question)
    if tokens <= token_budget:
        return Context(text=full, tokens=tokens, keywords=keywords)

    # Đánh số bảng theo đúng thứ tự in của render_markdown
    slots: list[_TableSlot] = []
    by_id: dict[int, _TableSlot] = {}
    for sheet in document.sheets:
        number = 0
        for block in _ordered_blocks(sheet):
            if isinstance(block, CleanTable):
                number += 1
                slot = _TableSlot(
                    sheet=sheet,
                    table=block,
                    number=number,
                    label=f"Sheet {sheet.name} / Bảng {number}",
                    score=table_score(block, keywords),
                )
                slots.append(slot)
                by_id[id(block)] = slot

    def total_tokens() -> int:
        return count_tokens(
            _assemble(document, by_id, _budget_note(token_budget, slots))
        )

    # Bảng khớp nhiều được ưu tiên; cùng điểm thì giữ thứ tự trong file
    candidates = sorted((s for s in slots if s.score > 0), key=lambda s: -s.score)
    for slot in candidates:
        options = [("full", _full_data(slot, max_rows))]
        partial = _partial_data(slot, keywords)
        if partial is not None:
            options.append(("partial", partial))
        for status, data in options:
            slot.data, slot.status = data, status
            if total_tokens() <= token_budget:
                break
            slot.data, slot.status = None, "omitted"

    text = _assemble(document, by_id, _budget_note(token_budget, slots))
    return Context(
        text=text,
        tokens=count_tokens(text),
        truncated=True,
        keywords=keywords,
        full_tables=[s.label for s in slots if s.status == "full"],
        partial_tables=[s.label for s in slots if s.status == "partial"],
        omitted_tables=[s.label for s in slots if s.status == "omitted"],
    )
