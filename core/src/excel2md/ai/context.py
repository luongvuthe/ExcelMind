"""Dựng ngữ cảnh (Markdown) gửi AI từ Document, giữ trong ngân sách token.

- Toàn bộ Markdown (KHÔNG rút gọn dòng, kể cả bảng > max_rows) vừa ngân sách: gửi hết.
- Không vừa: giữ front matter, mô tả và phần Cấu trúc của MỌI bảng; chỉ thêm dữ liệu cho các
  bảng có tên bảng/tên cột/giá trị khớp từ khóa trong câu hỏi, bảng khớp nhiều hơn được ưu
  tiên. Bảng khớp mà dữ liệu đầy đủ không vừa thì chỉ gửi các dòng khớp từ khóa (và dòng tổng);
  vẫn không vừa (hoặc không dòng nào khớp) thì gửi bản rút gọn max_rows (đầu/cuối + thống kê).
  Bảng không được gửi dữ liệu có ghi chú rõ để AI báo người dùng.
"""

from __future__ import annotations

import itertools
import math
import re
import sys
import unicodedata
from collections import Counter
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
from excel2md.transform import CleanTable, ColumnKind

from .config import DEFAULT_TOKEN_BUDGET, import_litellm

TokenCounter = Callable[[str], int]

# Không giới hạn số dòng khi dựng Markdown gửi AI (bảng lớn chỉ rút gọn khi vượt ngân sách)
UNLIMITED_ROWS = sys.maxsize
# Gửi dòng khớp: giữ các dòng có điểm >= tỉ lệ này × điểm cao nhất (xem row_scores)
ROW_SCORE_KEEP_RATIO = 0.5
# Cột chữ có tối đa từng này giá trị khác nhau là cột phân loại (phòng, lớp, chức vụ...)
CATEGORY_MAX_VALUES = 50
# Giá trị phân loại chiếm hơn tỉ lệ này số dòng (ví dụ "Nhân viên") không dùng để lọc
CATEGORY_MAX_SHARE = 0.5
# Ô chữ có ít nhất từng này từ, nêu nguyên cụm trong câu hỏi -> dòng được nêu đích danh
EXACT_CELL_MIN_WORDS = 2
EXACT_CELL_MAX_COUNT = 5
# Số có dấu phân cách ("7.860.000", "23,5"): ngưỡng so sánh, không phải từ khóa
_FORMATTED_NUMBER = re.compile(r"\d+(?:[.,]\d+)+")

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

# Ngữ cảnh gọn cho chế độ công cụ (build_tool_context): số dòng mẫu mỗi bảng; bảng có không
# quá TOOL_SAMPLE_ROWS × 2 dòng thì gửi đủ (gần như không tốn thêm)
TOOL_SAMPLE_ROWS = 5
TOOL_NOTE = (
    "> Ghi chú của ExcelMind: ngữ cảnh chỉ gồm Cấu trúc, vài dòng mẫu và các giá trị của cột "
    "phân loại; dữ liệu đầy đủ của mọi bảng truy vấn bằng công cụ query_table."
)
SAMPLE_NOTE = (
    "_(Chỉ gửi vài dòng mẫu, dòng được nêu trong câu hỏi và dòng tổng; các dòng khác bị lược, "
    "đánh dấu bằng dòng … — dùng query_table để đọc, lọc, đếm, tính.)_"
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
    ws = words(_FORMATTED_NUMBER.sub(" ", question))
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


def row_scores(table: CleanTable, keywords: list[str]) -> dict[int, float]:
    """Điểm của các dòng có khớp từ khóa: tổng trọng số kiểu IDF của từ khóa khớp.

    Trọng số log((n + 1) / số dòng chứa từ khóa): từ có ở gần mọi dòng ("nhân viên", họ "Lê")
    gần 0, từ hiếm (tên riêng, "phó phòng") cao.
    """
    # Từ khóa khớp tên bảng/tên cột chỉ cột cần đọc ("phòng", "chức vụ"), không phải giá trị
    # cần tìm: bỏ để không khớp nhầm giá trị (tên người "Phong", họ "Vũ")
    in_header = _matched(keywords, " ".join([table.title or "", *table.column_names]))
    keywords = [k for k in keywords if k not in in_header]
    if not keywords:
        return {}
    n = len(table.rows)
    # Khớp trong TỪNG Ô: cặp từ không được ghép qua hai ô ("…Phong" + "Hành chính")
    found = [
        set().union(
            *(
                _matched(keywords, format_value(v, c.kind))
                for v, c in zip(row, table.columns, strict=True)
                if v is not None
            )
        )
        for row in table.rows
    ]
    df = Counter(k for f in found for k in f)
    weight = {k: math.log((n + 1) / c) for k, c in df.items()}
    totals = set(table.total_indices)  # dòng tổng luôn được gửi, không chấm điểm
    return {
        i: sum(weight[k] for k in f)
        for i, f in enumerate(found)
        if f and i not in totals
    }


def filter_rows(table: CleanTable, question: str) -> list[int] | None:
    """Lọc theo cột phân loại: giá trị xuất hiện nguyên cụm trong câu hỏi.

    Cột chữ có <= CATEGORY_MAX_VALUES giá trị khác nhau; khác cột thì AND, cùng cột thì OR
    ("lớp K66CA và lớp K66CB"). Bỏ giá trị chiếm > CATEGORY_MAX_SHARE số dòng ("Nhân viên"
    trong câu "số nhân viên có chức vụ Phó phòng"). None nếu câu hỏi không nêu giá trị nào.
    """
    q = " " + " ".join(words(question)) + " "
    data = [i for i in range(len(table.rows)) if i not in set(table.total_indices)]
    if not data:
        return None
    conditions: list[tuple[int, set[str]]] = []
    for j, col in enumerate(table.columns):
        if col.kind != ColumnKind.TEXT:
            continue
        counts = Counter(
            " ".join(words(v))
            for i in data
            if isinstance(v := table.rows[i][j], str) and words(v)
        )
        if not counts or len(counts) > CATEGORY_MAX_VALUES:
            continue
        hits = {
            v
            for v, c in counts.items()
            if f" {v} " in q and c <= CATEGORY_MAX_SHARE * len(data)
        }
        if hits:
            conditions.append((j, hits))
    if not conditions:
        return None
    return [
        i
        for i in data
        if all(
            isinstance(v := table.rows[i][j], str) and " ".join(words(v)) in hits
            for j, hits in conditions
        )
    ]


def exact_cell_rows(table: CleanTable, question: str) -> list[int]:
    """Dòng có một ô chữ (>= EXACT_CELL_MIN_WORDS từ, giá trị hiếm trong cột: <=
    EXACT_CELL_MAX_COUNT dòng) mà cả giá trị xuất hiện nguyên cụm trong câu hỏi: tên người,
    tên vật tư... được nêu đích danh. Giá trị phổ biến ("Nhân viên") không tính."""
    q = " " + " ".join(words(question)) + " "
    totals = set(table.total_indices)
    data = [i for i in range(len(table.rows)) if i not in totals]
    found: set[int] = set()
    for j in range(len(table.columns)):
        cells: dict[str, list[int]] = {}
        for i in data:
            v = table.rows[i][j]
            if isinstance(v, str):
                ws = words(v)
                if len(ws) >= EXACT_CELL_MIN_WORDS:
                    cells.setdefault(" ".join(ws), []).append(i)
        for text, rows in cells.items():
            if len(rows) <= EXACT_CELL_MAX_COUNT and f" {text} " in q:
                found.update(rows)
    return sorted(found)


def matching_rows(
    table: CleanTable, keywords: list[str], question: str | None = None
) -> list[int]:
    """Dòng khớp từ khóa có điểm >= ROW_SCORE_KEEP_RATIO × điểm cao nhất.

    Xếp theo điểm giảm dần (cùng điểm giữ thứ tự trong bảng) để cắt bớt khi thiếu ngân sách.
    Có question thì các dòng nêu đích danh (exact_cell_rows) luôn được giữ và đứng đầu.
    """
    exact = exact_cell_rows(table, question) if question else []
    scores = row_scores(table, keywords)
    keep: list[int] = []
    if scores:
        best = max(scores.values())
        keep = [i for i, s in scores.items() if s >= ROW_SCORE_KEEP_RATIO * best]
        keep.sort(key=lambda i: (-scores[i], i))
    return exact + [i for i in keep if i not in set(exact)]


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


def _partial_data(slot: _TableSlot, rows: list[int]) -> list[str]:
    """Chỉ các dòng `rows` (chỉ số trong table.rows) + dòng tổng + thống kê."""
    table = slot.table
    shown = sorted(set(rows) | set(table.total_indices))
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


def _slots(document: Document, keywords: list[str]) -> list[_TableSlot]:
    """Một _TableSlot cho mỗi bảng, đánh số theo đúng thứ tự in của render_markdown."""
    slots: list[_TableSlot] = []
    for sheet in document.sheets:
        number = 0
        for block in _ordered_blocks(sheet):
            if isinstance(block, CleanTable):
                number += 1
                slots.append(
                    _TableSlot(
                        sheet=sheet,
                        table=block,
                        number=number,
                        label=f"Sheet {sheet.name} / Bảng {number}",
                        score=table_score(block, keywords),
                    )
                )
    return slots


def category_lines(table: CleanTable) -> list[str]:
    """Các giá trị của cột phân loại (cột chữ <= CATEGORY_MAX_VALUES giá trị, có lặp lại):
    để AI viết điều kiện lọc đúng chính tả mà không cần xem hết dữ liệu."""
    totals = set(table.total_indices)
    data = [i for i in range(len(table.rows)) if i not in totals]
    lines: list[str] = []
    for j, col in enumerate(table.columns):
        if col.kind != ColumnKind.TEXT:
            continue
        values: list[str] = []
        for i in data:
            v = table.rows[i][j]
            if isinstance(v, str) and v.strip() and v not in values:
                values.append(v)
        if 1 < len(values) <= CATEGORY_MAX_VALUES and len(values) < len(data):
            lines.append(f"- {col.name}: {'; '.join(values)}")
    if not lines:
        return []
    return ["Giá trị của các cột phân loại:", "", *lines]


def _sample_data(slot: _TableSlot, question: str, sample_rows: int) -> list[str]:
    table = slot.table
    if len(table.rows) <= sample_rows * 2:
        return _full_data(slot, UNLIMITED_ROWS)
    totals = set(table.total_indices)
    data = [i for i in range(len(table.rows)) if i not in totals]
    shown = sorted(
        set(data[:sample_rows]) | set(exact_cell_rows(table, question)) | totals
    )
    lines = [data_summary(table, None), SAMPLE_NOTE, ""]
    lines += data_lines(table, shown, slot.sheet.formulas)
    cats = category_lines(table)
    if cats:
        lines += ["", *cats]
    return lines


def build_tool_context(
    document: Document,
    question: str,
    count_tokens: TokenCounter,
    sample_rows: int = TOOL_SAMPLE_ROWS,
) -> Context:
    """Ngữ cảnh gọn cho chế độ công cụ: Cấu trúc mọi bảng + vài dòng mẫu + dòng được nêu
    đích danh trong câu hỏi + dòng tổng + giá trị cột phân loại. Mọi phép đọc/lọc/tính khác
    đi qua query_table (chạy trên toàn bộ dữ liệu), nên không cần ngân sách token: kích thước
    gần như không phụ thuộc số dòng."""
    keywords = extract_keywords(question)
    slots = _slots(document, keywords)
    for slot in slots:
        slot.data = _sample_data(slot, question, sample_rows)
        slot.status = "partial"
    text = _assemble(document, {id(s.table): s for s in slots}, [TOOL_NOTE])
    return Context(
        text=text,
        tokens=count_tokens(text),
        truncated=False,
        keywords=keywords,
    )


def build_context(
    document: Document,
    question: str,
    count_tokens: TokenCounter,
    token_budget: int = DEFAULT_TOKEN_BUDGET,
    max_rows: int = DEFAULT_MAX_ROWS,
) -> Context:
    """Dựng ngữ cảnh cho câu hỏi; count_tokens đếm token của một chuỗi theo model.

    Thử trước Markdown KHÔNG giới hạn số dòng: vừa ngân sách thì gửi hết. max_rows chỉ dùng
    cho cách rút gọn cuối cùng (dòng đầu/cuối + thống kê) khi file vượt ngân sách.
    """
    full = render_markdown(document, max_rows=UNLIMITED_ROWS)
    tokens = count_tokens(full)
    keywords = extract_keywords(question)
    if tokens <= token_budget:
        return Context(text=full, tokens=tokens, keywords=keywords)

    slots = _slots(document, keywords)
    by_id = {id(s.table): s for s in slots}

    def total_tokens() -> int:
        return count_tokens(
            _assemble(document, by_id, _budget_note(token_budget, slots))
        )

    # Bảng khớp nhiều được ưu tiên; cùng điểm thì giữ thứ tự trong file
    candidates = sorted((s for s in slots if s.score > 0), key=lambda s: -s.score)

    def fits(slot: _TableSlot, status: str, data: list[str]) -> bool:
        slot.data, slot.status = data, status
        if total_tokens() <= token_budget:
            return True
        slot.data, slot.status = None, "omitted"
        return False

    def fit_rows(slot: _TableSlot, ranked: list[int]) -> bool:
        """Gửi nhiều dòng khớp nhất (theo điểm) còn vừa ngân sách; tìm nhị phân số dòng."""
        if fits(slot, "partial", _partial_data(slot, ranked)):
            return True
        lo, hi, best = 1, len(ranked) - 1, 0
        while lo <= hi:
            mid = (lo + hi) // 2
            if fits(slot, "partial", _partial_data(slot, ranked[:mid])):
                best, lo = mid, mid + 1
            else:
                hi = mid - 1
        return best > 0 and fits(slot, "partial", _partial_data(slot, ranked[:best]))

    for slot in candidates:
        # Thứ tự: đủ mọi dòng -> dòng khớp từ khóa -> rút gọn đầu/cuối + thống kê
        if fits(slot, "full", _full_data(slot, UNLIMITED_ROWS)):
            continue
        ranked = filter_rows(slot.table, question)
        if not ranked:
            ranked = matching_rows(slot.table, keywords, question)
        if ranked and fit_rows(slot, ranked):
            continue
        if len(slot.table.rows) > max_rows:
            fits(slot, "partial", _full_data(slot, max_rows))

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
