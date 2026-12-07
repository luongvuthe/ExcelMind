"""Test bộ chạy đánh giá P7b bằng LLM giả (không gọi mạng, không tốn tiền).

Chạy (trong core/):  uv run --group eval pytest ../eval/tests
"""

from __future__ import annotations

import csv
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import run_eval as re_
from run_eval import (
    Client,
    Completion,
    ContextBuilder,
    Evaluator,
    ModeContext,
    Question,
    QuotaExhausted,
    extract_answer,
    normalize_text,
    number_candidates,
    parse_judge,
    rule_score,
)

BASE_MODES = [
    "raw_csv",
    "markitdown",
    "ours",
]  # không gồm ours_tools (cần model giả riêng)


def make_q(answer, answer_type="number", tolerance=0.0, **kw) -> Question:
    base = {
        "id": "f-q1",
        "file": "f.xlsx",
        "sheet": "Sheet1",
        "question": "Câu hỏi?",
        "answer": answer,
        "answer_type": answer_type,
        "tolerance": tolerance if answer_type in ("number", "percent") else None,
        "category": "lookup",
        "layout": ["simple"],
        "split": "dev",
        "source": "synthetic",
    }
    base.update(kw)
    return Question(**base)


# --- tách đáp án ---------------------------------------------------------


def test_extract_answer_last_marker():
    text = "Tính: 1 + 2\nĐÁP ÁN: 5\nGiải thích thêm\n**ĐÁP ÁN:** 3"
    assert extract_answer(text) == "3"


def test_extract_answer_fallback_last_line():
    assert extract_answer("Tổng là\n\n  12.500  \n") == "12.500"


def test_normalize_text():
    assert normalize_text("  Chi nhánh  ĐỐNG Đa. ") == "chi nhanh dong da"


# --- số -------------------------------------------------------------------


@pytest.mark.parametrize(
    ("token", "expected"),
    [
        ("1.500.000", [1500000.0]),
        ("1,234.5", [1234.5]),
        ("1.234,5", [1234.5]),
        ("85,3", [85.3]),
        ("7.33", [7.33]),
        ("1.500", [1.5, 1500.0]),  # mơ hồ: chấp nhận cả hai cách hiểu
        ("-12", [-12.0]),
    ],
)
def test_number_candidates(token, expected):
    assert number_candidates(token) == pytest.approx(expected)


def test_number_tolerance():
    q = make_q(7.33, tolerance=0.01)
    assert rule_score(q, "7.335").correct
    assert not rule_score(q, "7.4").correct
    assert rule_score(q, "khoảng 7,33 điểm").correct


def test_number_vn_thousands():
    q = make_q(12500000)
    assert rule_score(q, "12.500.000 đồng").correct
    assert rule_score(q, "12500000").correct


def test_percent_forms():
    q = make_q(85.3, "percent", tolerance=0.05)
    assert rule_score(q, "85,3%").correct
    assert rule_score(q, "0.853").correct  # tỉ lệ dạng thập phân
    assert not rule_score(q, "0.853%").correct


def test_insufficient_is_wrong():
    s = rule_score(make_q(5), "KHÔNG ĐỦ DỮ LIỆU")
    assert s is not None and not s.correct


# --- chữ, danh sách, ngày ---------------------------------------------------


def test_text_exact_after_normalize():
    q = make_q("Miền Bắc", "text")
    assert rule_score(q, "miền bắc.").correct
    assert rule_score(q, "Miền Nam") is None  # để LLM chấm


def test_list_as_set():
    q = make_q(["Nguyễn Ngọc Linh", "Phan Thu Hà"], "list")
    assert rule_score(q, "Phan Thu Hà; Nguyễn Ngọc Linh").correct
    assert rule_score(q, "Phan Thu Hà") is None


def test_date_formats():
    q = make_q("2025-10-03", "date")
    assert rule_score(q, "03/10/2025").correct
    assert rule_score(q, "2025-10-03").correct
    assert not rule_score(q, "2025-03-10").correct


def test_parse_judge():
    assert parse_judge('```json\n{"correct": true, "reason": "ok"}\n```').correct
    s = parse_judge('{"correct": false, "reason": "thiếu mục"}')
    assert not s.correct and s.reason == "thiếu mục"


# --- client: cache, thử lại, hết hạn mức ----------------------------------


class RateLimitError(Exception):
    pass


class ServiceUnavailableError(Exception):
    pass


def ok_completion(text="ĐÁP ÁN: 5"):
    calls = []

    def fn(model, messages):
        calls.append(messages)
        return Completion(text, 100, 10, 0.5)

    return fn, calls


def test_client_cache(tmp_path):
    fn, calls = ok_completion()
    c = Client("m", fn, rpm=0, cache_dir=tmp_path, sleep=lambda s: None)
    msgs = [{"role": "user", "content": "x"}]
    a = c.complete("k" * 64, msgs)
    b = c.complete("k" * 64, msgs)
    assert len(calls) == 1 and not a.cached and b.cached
    assert b.tokens_in == 100 and b.latency == 0.5


def test_client_offline_miss(tmp_path):
    fn, _ = ok_completion()
    c = Client("m", fn, rpm=0, cache_dir=tmp_path, offline=True)
    with pytest.raises(LookupError):
        c.complete("a" * 64, [])


def test_client_retries_429_and_503(tmp_path):
    sleeps: list[float] = []
    errors = [
        RateLimitError('quota "retryDelay": "7s"'),
        ServiceUnavailableError("high demand"),
    ]

    def fn(model, messages):
        if errors:
            raise errors.pop(0)
        return Completion("ĐÁP ÁN: 1", 1, 1, 0.1)

    c = Client("m", fn, rpm=0, cache_dir=tmp_path, sleep=sleeps.append)
    assert c.complete("b" * 64, []).text == "ĐÁP ÁN: 1"
    assert sleeps == [7.0, re_.BACKOFF_BASE * 2]


def test_client_daily_quota_stops(tmp_path):
    def fn(model, messages):
        raise RateLimitError("Quota exceeded: GenerateRequestsPerDayPerProjectPerModel")

    c = Client("m", fn, rpm=0, cache_dir=tmp_path, sleep=lambda s: None)
    with pytest.raises(QuotaExhausted):
        c.complete("c" * 64, [])


def test_client_non_retryable_raises(tmp_path):
    def fn(model, messages):
        raise ValueError("bad request")

    c = Client("m", fn, rpm=0, cache_dir=tmp_path, sleep=lambda s: None)
    with pytest.raises(ValueError):
        c.complete("d" * 64, [])


def test_rate_limiter_spacing():
    now = [0.0]
    slept: list[float] = []

    def sleep(s):
        slept.append(s)
        now[0] += s

    lim = re_.RateLimiter(30, clock=lambda: now[0], sleep=sleep)
    lim.wait()
    lim.wait()
    lim.wait()
    assert slept == [2.0, 2.0]


# --- đánh giá đầu-cuối với chế độ giả ---------------------------------------


class FakeBuilder(ContextBuilder):
    def __init__(self):
        super().__init__("m", count_tokens=len)

    def build(self, mode, q):
        return ModeContext(f"dữ liệu {mode}", truncated=(mode == "ours"))


def test_evaluator_end_to_end(tmp_path):
    answers = {
        "raw_csv": "ĐÁP ÁN: Miền Nam",
        "markitdown": "ĐÁP ÁN: KHÔNG ĐỦ DỮ LIỆU",
        "ours": "ĐÁP ÁN: Bắc",
    }

    def fn(model, messages):
        content = messages[-1]["content"]
        if "Đáp án chuẩn" in content:  # lượt chấm của LLM
            ok = "Đáp án cuối của hệ thống: Bắc" in content
            return Completion(
                f'{{"correct": {str(ok).lower()}, "reason": "r"}}', 5, 5, 0.1
            )
        mode = content.split("dữ liệu ")[1].split("\n")[0]
        return Completion(answers[mode], 50, 5, 0.2)

    client = Client("m", fn, rpm=0, cache_dir=tmp_path, sleep=lambda s: None)
    ev = Evaluator(client, FakeBuilder())
    q = make_q("Miền Bắc", "text", category="compare")
    rows, stopped = re_.run([q], BASE_MODES, ev)
    by_mode = {r["mode"]: r for r in rows}
    assert not stopped
    assert (
        by_mode["raw_csv"]["correct"] is False and by_mode["raw_csv"]["method"] == "llm"
    )
    assert (
        by_mode["markitdown"]["correct"] is False
        and by_mode["markitdown"]["method"] == "rule"
    )
    assert by_mode["ours"]["correct"] is True and by_mode["ours"]["truncated"] is True

    out = tmp_path / "r.csv"
    re_.write_results(out, rows)
    re_.write_results(
        out, [by_mode["ours"] | {"correct": False}]
    )  # gộp, không nhân đôi
    with out.open(encoding="utf-8-sig") as f:
        data = list(csv.DictReader(f))
    assert [d["mode"] for d in data] == BASE_MODES
    assert list(data[0])[:7] == [
        "id", "mode", "split", "correct", "tokens_in", "tokens_out", "latency",
    ]  # fmt: skip
    assert data[2]["correct"] == "False"


def test_raw_csv_and_markitdown_on_dataset():
    """Ba chế độ đọc được một file xlsx thật của bộ dữ liệu."""
    path = re_.FILES_DIR / "01_bang_diem.xlsx"
    if not path.exists():
        pytest.skip("chưa sinh bộ dữ liệu")
    raw = re_.raw_csv_text(path)
    assert raw.startswith("## Sheet: Sheet1\n") and "Lê Anh Quân" in raw
    assert "| Lê Anh Quân |" in re_.markitdown_text(path)
    ctx = ContextBuilder("m", count_tokens=len).build(
        "ours", make_q(1, file="01_bang_diem.xlsx")
    )
    assert "# Sheet: Sheet1" in ctx.text and "Lê Anh Quân" in ctx.text


def test_load_questions_real_dataset():
    qs = re_.load_questions()
    assert len(qs) >= 300
    assert {q.split for q in qs} == {"dev", "test"}
    assert all(isinstance(q.answer, (int, float, str, list)) for q in qs)


def test_context_hash_ignores_updated_line():
    a = "---\nsource: f.xlsx\nupdated: '2026-12-01T10:00:00+07:00'\n---\n# Sheet: S"
    b = a.replace("10:00:00", "11:30:00")
    assert re_.context_hash(a) == re_.context_hash(b)
    assert re_.context_hash(a) != re_.context_hash(a + "x")


def test_write_results_keeps_scored_row(tmp_path):
    out = tmp_path / "r.csv"
    good = {"id": "a", "mode": "ours", "correct": True, "tokens_in": 10}
    re_.write_results(out, [good])
    re_.write_results(out, [{"id": "a", "mode": "ours", "error": "LookupError"}])
    with out.open(encoding="utf-8-sig") as f:
        data = list(csv.DictReader(f))
    assert data[0]["correct"] == "True" and data[0]["error"] == ""


def test_run_stops_on_daily_quota_and_keeps_rows(tmp_path):
    """Hết hạn mức: dừng, các việc chưa chạy bị hủy, vẫn trả các dòng đã xong."""
    done: list[str] = []

    def fn(model, messages):
        if len(done) >= 2:
            raise RateLimitError(
                "Quota exceeded: GenerateRequestsPerDayPerProjectPerModel"
            )
        done.append("x")
        return Completion("ĐÁP ÁN: 5", 1, 1, 0.1)

    client = Client("m", fn, rpm=0, cache_dir=tmp_path, sleep=lambda s: None)
    ev = Evaluator(client, FakeBuilder())
    qs = [make_q(5, id=f"f-q{i}", question=f"Câu {i}?") for i in range(5)]
    rows, stopped = re_.run(qs, BASE_MODES, ev, workers=1)
    assert stopped
    assert len(rows) == 2 and all(r["correct"] for r in rows)


def test_ours_tools_mode_uses_tool_loop_and_caches(tmp_path):
    """ours_tools: vòng lặp công cụ chạy qua Client.call_raw (model giả), kết quả được cache."""
    from types import SimpleNamespace

    from excel2md.pipeline import convert

    fixtures = Path(__file__).resolve().parents[2] / "core" / "tests" / "fixtures"
    doc = convert(fixtures / "totals.xlsx")
    calls: list[dict] = []

    def resp(content=None, tool_args=None):
        tcs = None
        if tool_args is not None:
            fn = SimpleNamespace(name="query_table", arguments=json.dumps(tool_args))
            tcs = [SimpleNamespace(id="t1", function=fn)]
        msg = SimpleNamespace(content=content, tool_calls=tcs)
        usage = SimpleNamespace(prompt_tokens=50, completion_tokens=5)
        return SimpleNamespace(choices=[SimpleNamespace(message=msg)], usage=usage)

    def raw(**kw):
        calls.append(kw)
        if len(calls) == 1:
            return resp(
                tool_args={"aggregate": {"op": "sum", "column": "Lương cơ bản"}}
            )
        result = json.loads(kw["messages"][-1]["content"])
        return resp(f"ĐÁP ÁN: {result['value']}")

    class DocBuilder(FakeBuilder):
        def build(self, mode, q):
            return ModeContext("dữ liệu ours", document=doc)

    client = Client("m", rpm=0, cache_dir=tmp_path, raw=raw, sleep=lambda s: None)
    ev = Evaluator(client, DocBuilder())
    q = make_q(55000000, category="aggregate")
    row = ev.run_one(q, "ours_tools")
    assert row["correct"] is True and row["tool_calls"] == 1
    assert row["tokens_in"] == 100 and len(calls) == 2
    assert (
        "query_table" in calls[0]["messages"][0]["content"]
    )  # prompt có hướng dẫn công cụ
    assert calls[0]["temperature"] == 0
    again = ev.run_one(q, "ours_tools")  # lần 2: lấy từ cache
    assert again["correct"] is True and again["tool_calls"] == 1 and len(calls) == 2


def test_answer_key_backward_compatible():
    """Khóa cache của 3 chế độ cũ không đổi khi thêm ours_tools (tránh gọi lại API)."""
    q = make_q(1)
    old = re_.cache_key(
        "answer", re_.PROMPT_VERSION, "m", "ours", q.file, q.question,
        re_.context_hash("ctx"),
    )  # fmt: skip
    assert re_.answer_key("m", "ours", q, "ctx") == old
    assert re_.answer_key("m", "ours_tools", q, "ctx") != old


def test_client_recalls_empty_cached_response(tmp_path):
    texts = ["", "ĐÁP ÁN: 5"]

    def fn(model, messages):
        return Completion(texts.pop(0), 1, 1, 0.1)

    c = Client("m", fn, rpm=0, cache_dir=tmp_path, sleep=lambda s: None)
    assert c.complete("e" * 64, []).text == ""
    again = c.complete("e" * 64, [])  # rỗng trong cache: gọi lại
    assert again.text == "ĐÁP ÁN: 5" and not again.cached
    assert c.complete("e" * 64, []).cached


FIXTURES = Path(__file__).resolve().parents[2] / "core" / "tests" / "fixtures"


def test_naive_tool_reads_raw_and_keeps_total_row(tmp_path):
    """Công cụ đối chứng đọc thô bằng pandas: dòng 'Tổng cộng' bị cộng trùng (đúng như một
    agent pandas thông thường), còn query_table của ExcelMind thì không."""
    import openpyxl
    from naive_tools import NaiveWorkbook, execute_raw

    from excel2md.ai import run_query
    from excel2md.pipeline import convert

    path = tmp_path / "luong.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Lương"
    ws.append(["Họ và tên", "Lương"])
    for i in range(1, 5):
        ws.append([f"Người {i}", i * 1_000_000])
    ws.append(["Tổng cộng", 10_000_000])
    wb.save(path)

    book = NaiveWorkbook(path)
    q = {"aggregate": {"op": "sum", "column": "Lương"}}
    raw = execute_raw(book, "query_table", json.dumps(q))
    ours = run_query(convert(path), q)
    assert ours["value"] == 10_000_000
    assert raw["value"] == 20_000_000  # 4 người + dòng tổng
    assert "error" in execute_raw(book, "query_table", {"sheet": "Không có"})
    assert "error" in execute_raw(book, "query_table", {"header_row": 0})
    assert "error" in execute_raw(book, "khac", "{}")
    bad = execute_raw(
        book, "query_table", {"filters": [{"column": "X", "op": "=", "value": 1}]}
    )
    assert "Các cột" in bad["error"]


def test_raw_csv_tools_mode_uses_naive_tool(tmp_path):
    from types import SimpleNamespace

    from naive_tools import RAW_TOOL_SPEC, NaiveWorkbook

    calls: list[dict] = []

    def resp(content=None, tool_args=None):
        tcs = None
        if tool_args is not None:
            fn = SimpleNamespace(name="query_table", arguments=json.dumps(tool_args))
            tcs = [SimpleNamespace(id="t1", function=fn)]
        msg = SimpleNamespace(content=content, tool_calls=tcs)
        usage = SimpleNamespace(prompt_tokens=50, completion_tokens=5)
        return SimpleNamespace(choices=[SimpleNamespace(message=msg)], usage=usage)

    def raw(**kw):
        calls.append(kw)
        if len(calls) == 1:
            return resp(tool_args={"aggregate": {"op": "count"}})
        result = json.loads(kw["messages"][-1]["content"])
        return resp(f"ĐÁP ÁN: {result['value']}")

    class RawBuilder(FakeBuilder):
        def build(self, mode, q):
            return ModeContext("csv", document=NaiveWorkbook(FIXTURES / "totals.xlsx"))

    client = Client("m", rpm=0, cache_dir=tmp_path, raw=raw, sleep=lambda s: None)
    ev = Evaluator(client, RawBuilder())
    row = ev.run_one(
        make_q(5, category="count"), "raw_csv_tools"
    )  # 4 người + dòng tổng
    assert row["correct"] is True and row["tool_calls"] == 1
    assert calls[0]["tools"] == [RAW_TOOL_SPEC]
    assert "header_row" in calls[0]["messages"][0]["content"]


def test_new_tool_modes_have_own_cache_keys():
    q = make_q(1)
    keys = {re_.answer_key("m", m, q, "ctx") for m in re_.MODES}
    assert len(keys) == len(re_.MODES)
    assert re_.TOOL_MODES <= set(re_.MODES)


def test_empty_after_all_tool_rounds_is_final(tmp_path):
    """Rỗng sau khi dùng hết lượt công cụ = thất bại thật: lấy từ cache, không gọi lại."""
    from excel2md.ai.tools import MAX_TOOL_ROUNDS

    assert re_.MAX_TOOL_ROUNDS == MAX_TOOL_ROUNDS
    made: list[int] = []

    def producer() -> Completion:
        made.append(1)
        return Completion("", 9, 1, 0.1, tool_calls=MAX_TOOL_ROUNDS)

    c = Client("m", rpm=0, cache_dir=tmp_path, sleep=lambda s: None)
    assert c.complete("f" * 64, [], producer).text == ""
    again = c.complete("f" * 64, [], producer)
    assert again.cached and again.tool_calls == MAX_TOOL_ROUNDS and len(made) == 1
