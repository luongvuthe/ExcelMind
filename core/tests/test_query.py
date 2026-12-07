"""Test bộ truy vấn query_table (ai/query.py) và vòng lặp gọi công cụ (ai/tools.py)."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest
from test_ai import SPECIAL_NAME, SPECIAL_ROW, _sheet, big_workbook, count_chars

from excel2md.ai import ask
from excel2md.ai.context import (
    SAMPLE_NOTE,
    TOOL_NOTE,
    build_context,
    build_tool_context,
)
from excel2md.ai.query import run_query
from excel2md.ai.tools import execute_call, run_tool_loop
from excel2md.pipeline import build_document, convert
from excel2md.reader import Workbook

FIXTURES = Path(__file__).parent / "fixtures"


@pytest.fixture(scope="module")
def staff_doc():
    """10 nhân viên: phòng Kế toán (lẻ) / Kỹ thuật (chẵn), lương 10..19 triệu, tỉ lệ."""
    rows = [
        [
            f"NV{i}",
            f"Người {i}",
            "Kế toán" if i % 2 else "Kỹ thuật",
            10_000_000 + i * 1_000_000,
        ]
        for i in range(10)
    ]
    sheet = _sheet("Lương", ["Mã", "Họ và tên", "Phòng ban", "Lương"], rows)
    return build_document(Workbook(Path("staff.xlsx"), [sheet]))


def test_count_with_filters(staff_doc) -> None:
    r = run_query(
        staff_doc,
        {
            "filters": [
                {"column": "phong ban", "op": "=", "value": "ke toan"},
                {"column": "Lương", "op": ">", "value": 14_000_000},
            ],
            "aggregate": {"op": "count"},
        },
    )
    # Kế toán: i = 1,3,5,7,9 -> lương 11,13,15,17,19 triệu; > 14 triệu: 3 người
    assert r["value"] == 3 and r["matched_rows"] == 3
    assert r["source_rows"] == [7, 9, 11]  # dòng Excel (tiêu đề ở dòng 1)


def test_sum_mean_group(staff_doc) -> None:
    r = run_query(staff_doc, {"aggregate": {"op": "sum", "column": "Lương"}})
    assert r["value"] == sum(10_000_000 + i * 1_000_000 for i in range(10))
    g = run_query(
        staff_doc,
        {
            "group_by": "Phòng ban",
            "aggregate": {"op": "mean", "column": "Lương"},
            "sort": {"column": "value", "desc": True},
        },
    )
    assert [x["group"] for x in g["groups"]] == ["Kế toán", "Kỹ thuật"]
    assert g["groups"][0]["value"] == 15_000_000


def test_sort_limit_and_columns(staff_doc) -> None:
    r = run_query(
        staff_doc,
        {
            "sort": {"column": "Lương", "desc": True},
            "limit": 2,
            "columns": ["Họ và tên"],
        },
    )
    assert [x["Họ và tên"] for x in r["rows"]] == ["Người 9", "Người 8"]
    assert set(r["rows"][0]) == {"Dòng", "Họ và tên"}
    assert "note" in r


def test_vn_number_and_in_operator(staff_doc) -> None:
    r = run_query(
        staff_doc,
        {
            "filters": [
                {"column": "Lương", "op": ">=", "value": "18.000.000"},
                {"column": "Mã", "op": "in", "value": ["NV8", "NV9", "NV1"]},
            ]
        },
    )
    assert [x["Mã"] for x in r["rows"]] == ["NV8", "NV9"]


def test_errors_are_returned_not_raised(staff_doc) -> None:
    assert (
        "Các cột"
        in run_query(
            staff_doc, {"filters": [{"column": "Thưởng", "op": "=", "value": 1}]}
        )["error"]
    )
    assert "error" in run_query(
        staff_doc, {"aggregate": {"op": "sum", "column": "Phòng ban"}}
    )
    assert "error" in run_query(staff_doc, {"sheet": "Không có"})
    assert "error" in run_query(staff_doc, {"table": 3})
    assert "error" in run_query(
        staff_doc, {"filters": [{"column": "Mã", "op": ">", "value": "a"}]}
    )
    assert "error" in execute_call(staff_doc, "query_table", "{không phải json")
    assert "error" in execute_call(staff_doc, "xoa_file", "{}")


def test_totals_excluded_and_percent_units() -> None:
    doc = convert(FIXTURES / "totals.xlsx")
    total = run_query(doc, {"aggregate": {"op": "sum", "column": "Lương cơ bản"}})
    assert total["value"] == 55_000_000  # dòng "Tổng cộng" không bị cộng trùng
    assert total["matched_rows"] == 4


def _response(content: str | None = None, calls: list[dict] | None = None) -> Any:
    tool_calls = [
        SimpleNamespace(
            id=f"c{k}",
            function=SimpleNamespace(name=c["name"], arguments=json.dumps(c["args"])),
        )
        for k, c in enumerate(calls or [])
    ]
    message = SimpleNamespace(content=content, tool_calls=tool_calls or None)
    usage = SimpleNamespace(prompt_tokens=100, completion_tokens=10)
    return SimpleNamespace(choices=[SimpleNamespace(message=message)], usage=usage)


def test_tool_loop_runs_query_and_returns_answer(staff_doc) -> None:
    seen: list[list[dict]] = []
    script = [
        _response(
            calls=[{"name": "query_table", "args": {"aggregate": {"op": "count"}}}]
        ),
        _response("Có 10 nhân viên."),
    ]

    def call(messages, tools, choice):
        seen.append(list(messages))
        return script.pop(0)

    run = run_tool_loop(
        staff_doc, [{"role": "user", "content": "Bao nhiêu người?"}], call
    )
    assert run.text == "Có 10 nhân viên."
    assert run.calls[0]["result"]["value"] == 10
    assert run.input_tokens == 200 and run.output_tokens == 20
    tool_msg = seen[1][-1]
    assert tool_msg["role"] == "tool" and '"value": 10' in tool_msg["content"]
    assert seen[1][-2]["role"] == "assistant" and seen[1][-2]["tool_calls"]


def test_tool_loop_forces_answer_after_max_rounds(staff_doc) -> None:
    choices: list[str] = []

    def call(messages, tools, choice):
        choices.append(choice)
        if choice == "none":
            return _response("Hết lượt.")
        return _response(calls=[{"name": "query_table", "args": {}}])

    run = run_tool_loop(
        staff_doc, [{"role": "user", "content": "?"}], call, max_rounds=2
    )
    assert run.text == "Hết lượt." and choices == ["auto", "auto", "none"]
    assert len(run.calls) == 2


def test_tool_loop_retries_empty_answer_once(staff_doc) -> None:
    script = [
        _response(
            calls=[{"name": "query_table", "args": {"aggregate": {"op": "count"}}}]
        ),
        _response(""),  # rỗng: thử lại kèm lời nhắc, buộc trả lời
        _response("Có 10 nhân viên."),
    ]
    seen: list[tuple[str, str]] = []

    def call(messages, tools, choice):
        seen.append((choice, messages[-1]["role"]))
        return script.pop(0)

    run = run_tool_loop(staff_doc, [{"role": "user", "content": "?"}], call)
    assert run.text == "Có 10 nhân viên."
    assert seen[-1] == ("none", "user")


def test_tool_loop_gives_up_after_second_empty(staff_doc) -> None:
    def call(messages, tools, choice):
        return _response("")

    run = run_tool_loop(staff_doc, [{"role": "user", "content": "?"}], call)
    assert run.text == "" and run.calls == []


# ------------------------------------------- ngữ cảnh gọn cho chế độ công cụ (P7d)


@pytest.fixture(scope="module")
def big_doc():
    return build_document(big_workbook())


def test_tool_context_is_compact(big_doc) -> None:
    question = "Lương của Trịnh Công Sơn là bao nhiêu?"
    ctx = build_tool_context(big_doc, question, count_chars)
    text = ctx.text
    assert TOOL_NOTE in text and not ctx.truncated
    # Cấu trúc của cả 3 bảng, dữ liệu chỉ vài dòng mẫu + dòng được nêu tên
    assert text.count("Cấu trúc:") == 3
    assert "Nhân viên 1 |" in text and "Nhân viên 50 |" not in text
    assert f"| {SPECIAL_ROW} | {SPECIAL_NAME} |" in text
    assert "- Phòng ban: Kỹ thuật; Hành chính; Kế toán" in text
    # Cột tên (không lặp) không bị liệt kê như cột phân loại
    assert "- Họ và tên:" not in text
    full = build_context(big_doc, question, count_chars, token_budget=10**9)
    assert ctx.tokens * 5 < full.tokens


def test_tool_context_small_table_sent_in_full(staff_doc) -> None:
    text = build_tool_context(staff_doc, "?", count_chars).text
    assert all(f"Người {i} |" in text for i in range(10))
    assert SAMPLE_NOTE not in text


def test_ask_with_tools_uses_compact_context(monkeypatch, big_doc) -> None:
    from test_ai import FakeLiteLLM

    fake = FakeLiteLLM()
    monkeypatch.setitem(sys.modules, "litellm", fake)
    answer = ask(big_doc, "Tổng lương?", "m", tools=True, count_tokens=count_chars)
    assert answer.text == fake.reply and answer.tool_calls == []
    user = fake.calls[0]["messages"][-1]["content"]
    assert TOOL_NOTE in user and "Nhân viên 50 |" not in user
    assert fake.calls[0]["tools"][0]["function"]["name"] == "query_table"


def test_tool_loop_custom_spec_and_executor(staff_doc) -> None:
    spec = {"type": "function", "function": {"name": "khac", "parameters": {}}}
    seen: list[tuple[str, Any]] = []
    script = [
        _response(calls=[{"name": "khac", "args": {"x": 1}}]),
        _response("Xong."),
    ]

    def call(messages, tools, choice):
        assert tools == [spec]
        return script.pop(0)

    def execute(name, arguments):
        seen.append((name, json.loads(arguments)))
        return {"ok": True}

    run = run_tool_loop(
        staff_doc, [{"role": "user", "content": "?"}], call, tool_spec=spec,
        execute=execute,
    )  # fmt: skip
    assert run.text == "Xong." and seen == [("khac", {"x": 1})]
    assert run.calls[0]["result"] == {"ok": True}
