"""Test hỏi đáp AI (P6): cấu hình, dựng ngữ cảnh theo ngân sách token, prompt, ask, CLI.

LiteLLM được thay bằng module giả trong sys.modules nên test không gọi mạng, không tốn tiền
và không phải import litellm (mất vài giây).
"""

from __future__ import annotations

import sys
import types
from pathlib import Path
from typing import Any

import pytest
from typer.testing import CliRunner

from excel2md.ai import (
    SYSTEM_PROMPT,
    AIError,
    Answer,
    AnswerStream,
    ask,
    build_context,
    build_messages,
    extract_keywords,
    load_config,
)
from excel2md.ai.config import BUDGET_ENV, DEFAULT_TOKEN_BUDGET, MODEL_ENV
from excel2md.ai.context import (
    NO_ROOM_NOTE,
    OMITTED_NOTE,
    PARTIAL_NOTE,
    exact_cell_rows,
    filter_rows,
    matching_rows,
    normalize,
    table_score,
)
from excel2md.ai.prompts import MAX_HISTORY_ANSWER_CHARS, MAX_HISTORY_TURNS
from excel2md.ai.qa import to_ai_error
from excel2md.cli import app
from excel2md.export import render_markdown
from excel2md.pipeline import build_document, convert
from excel2md.reader import Cell, Sheet, Workbook
from excel2md.reader.models import compute_bounds

FIXTURES = Path(__file__).parent / "fixtures"
MODEL = "gemini/test-model"


def count_chars(text: str) -> int:
    """Bộ đếm token giả: 4 ký tự = 1 token."""
    return len(text) // 4


# ------------------------------------------------------------ LiteLLM giả


class FakeLiteLLM(types.ModuleType):
    """Module giả thay litellm: ghi lại tham số, trả câu trả lời dựng sẵn."""

    def __init__(self) -> None:
        super().__init__("litellm")
        self.calls: list[dict[str, Any]] = []
        self.reply = "Tổng lương là 55.000.000 (Sheet Lương, dòng 2-5)."
        self.usage: dict[str, int] | None = {
            "prompt_tokens": 120,
            "completion_tokens": 15,
        }
        self.error: Exception | None = None

    def token_counter(self, model: str = "", text: str = "", **_: Any) -> int:
        return count_chars(text)

    def completion(self, **kwargs: Any) -> Any:
        self.calls.append(kwargs)
        if self.error is not None:
            raise self.error
        if kwargs.get("stream"):
            return self._stream()
        response: dict[str, Any] = {"choices": [{"message": {"content": self.reply}}]}
        if self.usage is not None:
            response["usage"] = self.usage
        return response

    def _stream(self) -> Any:
        words = self.reply.split(" ")
        for i, w in enumerate(words):
            piece = w if i == len(words) - 1 else w + " "
            yield {"choices": [{"delta": {"content": piece}}]}
        if self.usage is not None:
            yield {"choices": [], "usage": self.usage}


class AuthenticationError(Exception):
    """Cùng tên lớp với litellm.AuthenticationError."""


@pytest.fixture
def fake_litellm(monkeypatch: pytest.MonkeyPatch) -> FakeLiteLLM:
    fake = FakeLiteLLM()
    monkeypatch.setitem(sys.modules, "litellm", fake)
    return fake


# ---------------------------------------------------------- workbook giả lập

N_ROWS = 100
SPECIAL_NAME = "Trịnh Công Sơn"
SPECIAL_ROW = 31  # dòng Excel của SPECIAL_NAME


def _sheet(name: str, header: list[str], rows: list[list[Any]]) -> Sheet:
    cells: dict[tuple[int, int], Cell] = {}
    for c, h in enumerate(header, start=1):
        cells[(1, c)] = Cell(1, c, h)
    for r, values in enumerate(rows, start=2):
        for c, v in enumerate(values, start=1):
            dtype = "number" if isinstance(v, (int, float)) else "string"
            cells[(r, c)] = Cell(r, c, v, data_type=dtype)
    n_rows, n_cols = compute_bounds(cells, [])
    return Sheet(name, False, n_rows, n_cols, cells, [])


def big_workbook() -> Workbook:
    """Ba sheet, mỗi sheet một bảng 100 dòng: Nhân sự, Kho hàng, Doanh thu."""
    staff = [
        [
            SPECIAL_NAME if i == SPECIAL_ROW - 1 else f"Nhân viên {i}",
            ["Kế toán", "Kỹ thuật", "Hành chính"][i % 3],
            10_000_000 + i * 100_000,
        ]
        for i in range(1, N_ROWS + 1)
    ]
    stock = [
        [f"Mặt hàng {i}", i * 7, "Kho Bắc" if i % 2 else "Kho Nam"]
        for i in range(1, N_ROWS + 1)
    ]
    sales = [
        [
            ["Hải Phòng", "Đà Nẵng", "Cần Thơ"][i % 3],
            f"Tháng {i % 12 + 1}",
            i * 1_000_000,
        ]
        for i in range(1, N_ROWS + 1)
    ]
    sheets = [
        _sheet("Nhân sự", ["Họ và tên", "Phòng ban", "Lương"], staff),
        _sheet("Kho hàng", ["Mặt hàng", "Tồn kho", "Vị trí"], stock),
        _sheet("Kinh doanh", ["Chi nhánh", "Kỳ", "Doanh thu"], sales),
    ]
    return Workbook(Path("big.xlsx"), sheets)


@pytest.fixture(scope="module")
def big_doc():
    return build_document(big_workbook())


def base_tokens(doc, question: str) -> int:
    """Số token khi không gửi dữ liệu bảng nào (ngân sách 1 token)."""
    return build_context(doc, question, count_chars, token_budget=1).tokens


# --------------------------------------------------------------------- config


def test_load_config_from_env(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv(MODEL_ENV, "ollama/qwen3")
    monkeypatch.delenv(BUDGET_ENV, raising=False)
    cfg = load_config()
    assert cfg.model == "ollama/qwen3"
    assert cfg.token_budget == DEFAULT_TOKEN_BUDGET
    # Tham số dòng lệnh được ưu tiên
    assert load_config("gemini/x", 500).model == "gemini/x"
    assert load_config("gemini/x", 500).token_budget == 500


def test_load_config_from_dotenv(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.delenv(MODEL_ENV, raising=False)
    monkeypatch.delenv(BUDGET_ENV, raising=False)
    (tmp_path / ".env").write_text(
        f"{MODEL_ENV}=gemini/tu-file-env\n{BUDGET_ENV}=1234\n", encoding="utf-8"
    )
    sub = tmp_path / "sub"
    sub.mkdir()
    monkeypatch.chdir(sub)  # .env nằm ở thư mục cha vẫn được tìm thấy
    try:
        cfg = load_config()
        assert cfg.model == "gemini/tu-file-env"
        assert cfg.token_budget == 1234
    finally:
        # load_dotenv ghi vào os.environ: dọn để không ảnh hưởng test khác
        import os

        os.environ.pop(MODEL_ENV, None)
        os.environ.pop(BUDGET_ENV, None)


def test_load_config_errors(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.chdir(tmp_path)
    monkeypatch.delenv(MODEL_ENV, raising=False)
    with pytest.raises(AIError, match=MODEL_ENV):
        load_config()
    monkeypatch.setenv(MODEL_ENV, "gemini/x")
    monkeypatch.setenv(BUDGET_ENV, "nhieu")
    with pytest.raises(AIError, match="số nguyên"):
        load_config()
    with pytest.raises(AIError):
        load_config(token_budget=0)


def test_env_example_and_gitignore() -> None:
    core = Path(__file__).parents[1]
    example = (core / ".env.example").read_text(encoding="utf-8")
    assert MODEL_ENV in example
    assert not (core.parent / ".env.example").exists()  # chỉ một file mẫu
    ignore = (core.parent / ".gitignore").read_text(encoding="utf-8").splitlines()
    assert ".env" in ignore


# ------------------------------------------------------------------- từ khóa


def test_normalize_and_keywords() -> None:
    assert normalize("Đà Nẵng ĐƯỜNG") == "da nang duong"
    kws = extract_keywords("Tổng lương của phòng Kế toán là bao nhiêu?")
    assert "luong" in kws and "ke toan" in kws and "phong" in kws
    assert "bao" not in kws and "cua" not in kws and "la" not in kws
    # Số ngắn bị bỏ, số dài (năm, mã) được giữ
    assert "3" not in extract_keywords("tháng 3")
    assert "2024" in extract_keywords("năm 2024")


def test_table_score_header_beats_values(big_doc) -> None:
    staff = big_doc.sheets[0].tables[0]
    stock = big_doc.sheets[1].tables[0]
    kws = extract_keywords("lương phòng kế toán")
    assert table_score(staff, kws) > table_score(stock, kws) == 0
    # Khớp nguyên từ: "an" không khớp "Nam"/"Lan"
    assert table_score(stock, ["an"]) == 0


def test_matching_rows(big_doc) -> None:
    staff = big_doc.sheets[0].tables[0]
    rows = matching_rows(staff, extract_keywords(f"Lương của {SPECIAL_NAME}?"))
    assert [staff.source_rows[i] for i in rows] == [SPECIAL_ROW]


# ---------------------------------------------------------------- ngữ cảnh


def test_context_fits_budget_sends_everything() -> None:
    doc = convert(FIXTURES / "totals.xlsx")
    full = render_markdown(doc)
    ctx = build_context(
        doc, "Tổng lương?", count_chars, token_budget=DEFAULT_TOKEN_BUDGET
    )
    assert not ctx.truncated
    assert ctx.text == full
    assert ctx.tokens == count_chars(full)


def test_context_over_budget_selects_matching_table(big_doc) -> None:
    question = "Doanh thu của chi nhánh Đà Nẵng là bao nhiêu?"
    full_tokens = count_chars(render_markdown(big_doc))
    budget = full_tokens // 2
    ctx = build_context(big_doc, question, count_chars, token_budget=budget)

    assert ctx.truncated
    assert ctx.tokens <= budget
    assert ctx.full_tables == ["Sheet Kinh doanh / Bảng 1"]
    assert ctx.omitted_tables == ["Sheet Nhân sự / Bảng 1", "Sheet Kho hàng / Bảng 1"]
    text = ctx.text
    # Phần Cấu trúc của mọi bảng vẫn có
    for col in ("Họ và tên", "Tồn kho", "Doanh thu"):
        assert f"| {col} |" in text
    # Dữ liệu chỉ có ở bảng khớp
    assert "| Đà Nẵng |" in text
    assert "Nhân viên 5" not in text and "Mặt hàng 5" not in text
    assert text.count(OMITTED_NOTE) == 2
    assert "ngữ cảnh đã bị rút gọn" in text
    # Thứ tự sheet giữ nguyên như file gốc
    assert text.index("# Sheet: Nhân sự") < text.index("# Sheet: Kinh doanh")


def test_context_prefers_higher_score(big_doc) -> None:
    # Khớp cả hai bảng (Lương, Phòng ban là tên cột Nhân sự; "Kho Bắc" là giá trị ở Kho hàng),
    # chỉ đủ chỗ cho một bảng: bảng khớp tên cột (điểm cao hơn) được chọn
    question = "Lương của phòng ban Kỹ thuật và hàng ở Kho Bắc?"
    one_table = count_chars("\n".join(render_markdown(big_doc).split("# Sheet:")[1:2]))
    budget = base_tokens(big_doc, question) + one_table + 50
    ctx = build_context(big_doc, question, count_chars, token_budget=budget)
    assert ctx.tokens <= budget
    staff, stock = "Sheet Nhân sự / Bảng 1", "Sheet Kho hàng / Bảng 1"
    assert staff in ctx.full_tables
    assert stock not in ctx.full_tables
    # Bảng khớp nhưng không đủ chỗ cho dữ liệu đầy đủ thì gửi dòng khớp hoặc ghi rõ lý do
    assert stock in ctx.partial_tables or NO_ROOM_NOTE in ctx.text


def test_context_partial_rows_when_table_too_big(big_doc) -> None:
    question = f"Lương của {SPECIAL_NAME}?"
    budget = base_tokens(big_doc, question) + 400
    ctx = build_context(big_doc, question, count_chars, token_budget=budget)
    assert ctx.tokens <= budget
    assert ctx.partial_tables == ["Sheet Nhân sự / Bảng 1"]
    assert PARTIAL_NOTE in ctx.text
    assert f"| {SPECIAL_ROW} | {SPECIAL_NAME} | Kế toán | 13000000 |" in ctx.text
    assert "Nhân viên 5 " not in ctx.text
    assert "| … |" in ctx.text


def test_context_no_keywords_sends_structure_only(big_doc) -> None:
    ctx = build_context(big_doc, "???", count_chars, token_budget=500)
    assert ctx.truncated
    assert ctx.full_tables == [] and ctx.partial_tables == []
    assert len(ctx.omitted_tables) == 3


# ------------------------------------------------------------------- prompt


def test_system_prompt_rules() -> None:
    assert "Chỉ trả lời dựa trên dữ liệu được cung cấp" in SYSTEM_PROMPT
    assert "(Sheet X, dòng Y)" in SYSTEM_PROMPT
    assert "KHÔNG cộng dòng tổng" in SYSTEM_PROMPT
    assert "rút gọn" in SYSTEM_PROMPT and "không đủ dữ liệu" in SYSTEM_PROMPT


def test_build_messages() -> None:
    msgs = build_messages("# Sheet: A", "  Tổng là bao nhiêu? ")
    assert [m["role"] for m in msgs] == ["system", "user"]
    assert "# Sheet: A" in msgs[1]["content"]
    assert msgs[1]["content"].endswith("Câu hỏi: Tổng là bao nhiêu?")


# ---------------------------------------------------------------------- ask


def test_ask_no_stream(fake_litellm: FakeLiteLLM) -> None:
    doc = convert(FIXTURES / "totals.xlsx")
    answer = ask(doc, "Tổng lương?", MODEL)
    assert isinstance(answer, Answer)
    assert answer.text == fake_litellm.reply
    assert (answer.input_tokens, answer.output_tokens) == (120, 15)
    assert answer.elapsed >= 0
    assert answer.model == MODEL
    call = fake_litellm.calls[0]
    assert call["model"] == MODEL and not call.get("stream")
    assert call["messages"][0]["content"] == SYSTEM_PROMPT
    assert "Nguyễn Thị Lan" in call["messages"][1]["content"]


def test_ask_stream(fake_litellm: FakeLiteLLM) -> None:
    doc = convert(FIXTURES / "totals.xlsx")
    result = ask(doc, "Tổng lương?", MODEL, stream=True)
    assert isinstance(result, AnswerStream)
    assert result.answer is None
    chunks = list(result)
    assert len(chunks) > 1
    assert "".join(chunks) == fake_litellm.reply
    assert result.answer is not None
    assert result.answer.text == fake_litellm.reply
    assert result.answer.output_tokens == 15
    call = fake_litellm.calls[0]
    assert call["stream"] is True
    assert call["stream_options"] == {"include_usage": True}


def test_ask_counts_tokens_without_usage(fake_litellm: FakeLiteLLM) -> None:
    fake_litellm.usage = None
    doc = convert(FIXTURES / "totals.xlsx")
    answer = ask(doc, "Tổng lương?", MODEL)
    assert answer.output_tokens == count_chars(fake_litellm.reply)
    assert answer.input_tokens > answer.context.tokens  # gồm cả system prompt
    stream = ask(doc, "Tổng lương?", MODEL, stream=True)
    list(stream)
    assert stream.answer.output_tokens == count_chars(fake_litellm.reply)


def test_ask_uses_budget(fake_litellm: FakeLiteLLM, big_doc) -> None:
    answer = ask(big_doc, "Doanh thu Đà Nẵng?", MODEL, token_budget=3000)
    assert answer.context.truncated
    assert "Mặt hàng 5" not in fake_litellm.calls[0]["messages"][1]["content"]


def test_ask_errors(fake_litellm: FakeLiteLLM) -> None:
    doc = convert(FIXTURES / "totals.xlsx")
    with pytest.raises(AIError, match="trống"):
        ask(doc, "   ", MODEL)
    fake_litellm.error = AuthenticationError("401 key=sk-bi-mat")
    with pytest.raises(AIError, match="API key") as info:
        ask(doc, "Tổng lương?", MODEL)
    assert "sk-bi-mat" not in str(info.value)


def test_build_messages_history() -> None:
    """P11b: các lượt trước thành cặp user/assistant (chỉ chữ); không history thì như cũ."""
    plain = build_messages("DATA", "Câu 3?")
    assert build_messages("DATA", "Câu 3?", []) == plain
    assert build_messages("DATA", "Câu 3?", None) == plain
    assert [m["role"] for m in plain] == ["system", "user"]

    history = [
        {"question": "Câu 1?", "answer": "Đáp 1"},
        {"question": "  ", "answer": "bỏ vì thiếu câu hỏi"},
        {"question": "Câu 2?", "answer": "x" * (MAX_HISTORY_ANSWER_CHARS + 50)},
    ]
    msgs = build_messages("DATA", "Câu 3?", history)
    assert [m["role"] for m in msgs] == [
        "system",
        "user",
        "assistant",
        "user",
        "assistant",
        "user",
    ]
    assert (
        msgs[0]["content"].startswith(SYSTEM_PROMPT)
        and msgs[0]["content"] != SYSTEM_PROMPT
    )
    assert msgs[1]["content"] == "Câu 1?" and msgs[2]["content"] == "Đáp 1"
    assert msgs[4]["content"].endswith(" …")
    assert len(msgs[4]["content"]) == MAX_HISTORY_ANSWER_CHARS + 2
    # dữ liệu chỉ đi kèm câu hỏi cuối
    assert "DATA" in msgs[-1]["content"] and "Câu 3?" in msgs[-1]["content"]
    assert all("DATA" not in m["content"] for m in msgs[1:-1])

    many = [
        {"question": f"Q{i}", "answer": f"A{i}"} for i in range(MAX_HISTORY_TURNS + 5)
    ]
    kept = build_messages("D", "Q?", many)[1:-1]
    assert len(kept) == 2 * MAX_HISTORY_TURNS
    assert kept[-1]["content"] == f"A{MAX_HISTORY_TURNS + 4}"


def test_ask_with_history(fake_litellm: FakeLiteLLM) -> None:
    doc = convert(FIXTURES / "totals.xlsx")
    history = [{"question": "Tổng lương?", "answer": "55.000.000"}]
    ask(doc, "Còn trung bình?", MODEL, history=history)
    msgs = fake_litellm.calls[0]["messages"]
    assert [m["role"] for m in msgs] == ["system", "user", "assistant", "user"]
    assert msgs[1]["content"] == "Tổng lương?" and msgs[2]["content"] == "55.000.000"
    assert "Còn trung bình?" in msgs[3]["content"]

    stream = ask(doc, "Còn trung bình?", MODEL, stream=True, history=history)
    list(stream)
    assert [m["role"] for m in fake_litellm.calls[1]["messages"]] == [
        "system",
        "user",
        "assistant",
        "user",
    ]


def test_to_ai_error_auth_kind() -> None:
    assert to_ai_error(AuthenticationError("sk-1")).kind == "auth"

    class PermissionDeniedError(Exception):
        pass

    err = to_ai_error(PermissionDeniedError("x"))
    assert err.kind == "auth" and "quyền" in str(err)

    class BadRequestError(Exception):
        pass

    gemini = to_ai_error(BadRequestError("400 API key not valid. key=AIza-secret"))
    assert gemini.kind == "auth" and "AIza" not in str(gemini)
    other = to_ai_error(BadRequestError("bad model"))
    assert other.kind is None and "không hợp lệ" in str(other)
    assert to_ai_error(RuntimeError("x")).kind is None


def test_to_ai_error_uses_parent_class() -> None:
    class ContextWindowExceededError(ValueError):
        pass

    class Sub(ContextWindowExceededError):
        pass

    assert "Ngữ cảnh quá dài" in str(to_ai_error(Sub()))
    assert "RuntimeError" in str(to_ai_error(RuntimeError("x")))


# ---------------------------------------------------------------------- CLI

runner = CliRunner()


@pytest.fixture
def cli_env(monkeypatch: pytest.MonkeyPatch, tmp_path: Path, fake_litellm: FakeLiteLLM):
    monkeypatch.chdir(tmp_path)  # không đọc .env thật của người dùng
    monkeypatch.setenv(MODEL_ENV, MODEL)
    monkeypatch.delenv(BUDGET_ENV, raising=False)
    return fake_litellm


def test_cli_ask_stream(cli_env: FakeLiteLLM) -> None:
    result = runner.invoke(app, ["ask", str(FIXTURES / "totals.xlsx"), "Tổng lương?"])
    assert result.exit_code == 0, result.output
    assert cli_env.reply in result.stdout
    assert "token vào: 120" in result.stderr
    assert cli_env.calls[0]["stream"] is True
    assert cli_env.calls[0]["model"] == MODEL


def test_cli_ask_no_stream_and_model(cli_env: FakeLiteLLM) -> None:
    result = runner.invoke(
        app,
        [
            "ask",
            str(FIXTURES / "totals.xlsx"),
            "Tổng lương?",
            "--no-stream",
            "--model",
            "ollama/khac",
        ],
    )
    assert result.exit_code == 0, result.output
    assert cli_env.reply in result.stdout
    assert not cli_env.calls[0].get("stream")
    assert cli_env.calls[0]["model"] == "ollama/khac"


def test_cli_ask_errors(
    cli_env: FakeLiteLLM, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    result = runner.invoke(app, ["ask", str(tmp_path / "khong_co.xlsx"), "?"])
    assert result.exit_code == 1
    assert "Không tìm thấy" in result.output

    cli_env.error = AuthenticationError("401")
    result = runner.invoke(app, ["ask", str(FIXTURES / "totals.xlsx"), "Tổng?"])
    assert result.exit_code == 1
    assert "Lỗi: API key" in result.output
    assert "Traceback" not in result.output

    monkeypatch.delenv(MODEL_ENV)
    result = runner.invoke(app, ["ask", str(FIXTURES / "totals.xlsx"), "Tổng?"])
    assert result.exit_code == 1
    assert MODEL_ENV in result.output


def test_cli_help_lists_ask() -> None:
    result = runner.invoke(app, ["--help"])
    assert result.exit_code == 0
    assert "ask" in result.output


# ------------------------------------------------ bảng lớn hơn max_rows (P7b)

LONG_ROWS = 300
LONG_SPECIAL_ROW = 151  # giữa bảng: bị lược nếu rút gọn đầu/cuối


@pytest.fixture(scope="module")
def long_doc():
    rows = [
        [
            SPECIAL_NAME if r == LONG_SPECIAL_ROW else f"Nhân viên {r}",
            ["Kế toán", "Kỹ thuật"][r % 2],
            10_000_000 + r * 1_000,
        ]
        for r in range(2, LONG_ROWS + 2)
    ]
    sheet = _sheet("Lương", ["Họ và tên", "Phòng ban", "Lương"], rows)
    return build_document(Workbook(Path("long.xlsx"), [sheet]))


def test_context_long_table_fits_budget_sends_all_rows(long_doc) -> None:
    # Bảng 300 dòng > max_rows (200) nhưng vừa ngân sách: gửi đủ, không rút gọn
    ctx = build_context(
        long_doc, "Lương của ai cao nhất?", count_chars, token_budget=10**6
    )
    assert not ctx.truncated
    assert f"| {LONG_SPECIAL_ROW} | {SPECIAL_NAME} |" in ctx.text
    assert "| … |" not in ctx.text
    assert ctx.text == render_markdown(long_doc, max_rows=10**9)


def test_context_long_table_over_budget_sends_matching_rows(long_doc) -> None:
    question = f"Lương của {SPECIAL_NAME}?"
    full = count_chars(render_markdown(long_doc, max_rows=10**9))
    ctx = build_context(long_doc, question, count_chars, token_budget=full // 3)
    assert ctx.truncated and ctx.partial_tables == ["Sheet Lương / Bảng 1"]
    assert PARTIAL_NOTE in ctx.text
    assert f"| {LONG_SPECIAL_ROW} | {SPECIAL_NAME} |" in ctx.text


def test_context_long_table_falls_back_to_shortened(long_doc) -> None:
    # Không dòng nào khớp giá trị (chỉ khớp tên cột): gửi bản rút gọn đầu/cuối + thống kê
    full = count_chars(render_markdown(long_doc, max_rows=10**9))
    ctx = build_context(
        long_doc, "Lương trung bình?", count_chars, token_budget=full // 3
    )
    assert ctx.truncated and ctx.partial_tables == ["Sheet Lương / Bảng 1"]
    assert ctx.tokens <= full // 3
    assert "| … |" in ctx.text and "Nhân viên 2 " in ctx.text
    assert "Thống kê" in ctx.text


def test_ask_allows_temperature_param(fake_litellm: FakeLiteLLM) -> None:
    doc = convert(FIXTURES / "totals.xlsx")
    ask(doc, "Tổng lương?", "gemini/x")
    call = fake_litellm.calls[-1]
    assert call["temperature"] == 0
    assert call["allowed_openai_params"] == ["temperature"]


def test_matching_rows_ignores_common_words(long_doc) -> None:
    # "nhân viên" có ở gần mọi dòng: không làm mọi dòng thành "khớp"
    table = long_doc.sheets[0].tables[0]
    kws = extract_keywords(f"Lương của nhân viên {SPECIAL_NAME} phòng Kế toán?")
    rows = matching_rows(table, kws)
    assert rows[0] == table.source_rows.index(LONG_SPECIAL_ROW)
    assert len(rows) == 1


def test_context_long_table_top_rows_when_matches_too_many(long_doc) -> None:
    # Dòng khớp quá nhiều so với ngân sách: gửi số dòng điểm cao nhất còn vừa
    question = "Lương phòng Kế toán?"  # khớp 150 dòng
    budget = base_tokens(long_doc, question) + 2000
    ctx = build_context(long_doc, question, count_chars, token_budget=budget)
    assert ctx.tokens <= budget
    assert ctx.partial_tables == ["Sheet Lương / Bảng 1"]
    assert "| Kế toán |" in ctx.text and "| Kỹ thuật |" not in ctx.text


def test_filter_rows_by_category(long_doc) -> None:
    table = long_doc.sheets[0].tables[0]
    rows = filter_rows(table, "Tổng lương của phòng Kế toán?")
    assert rows is not None and len(rows) == LONG_ROWS // 2
    assert all(table.rows[i][1] == "Kế toán" for i in rows)
    # Hai giá trị cùng cột: OR
    both = filter_rows(table, "So sánh phòng Kế toán và phòng Kỹ thuật")
    assert both is not None and len(both) == LONG_ROWS
    # Không nêu giá trị phân loại nào
    assert filter_rows(table, f"Lương của {SPECIAL_NAME}?") is None


def test_keywords_skip_formatted_numbers() -> None:
    kws = extract_keywords(
        "lương nhỏ hơn 7.860.000 đồng, ngày công dưới 23,5, năm 2024"
    )
    assert "860" not in kws and "000" not in kws and "2024" in kws


def test_matching_rows_keeps_named_rows(long_doc) -> None:
    # So sánh hai người: cả hai dòng được giữ dù tên gồm âm tiết phổ biến
    table = long_doc.sheets[0].tables[0]
    q = f"So sánh lương của Nhân viên 20 với {SPECIAL_NAME}"
    rows = matching_rows(table, extract_keywords(q), q)
    names = {table.rows[i][0] for i in rows[:2]}
    assert names == {"Nhân viên 20", SPECIAL_NAME}


def test_exact_cell_rows_ignores_common_values(long_doc) -> None:
    # "Kế toán" xuất hiện ở 150 dòng: không coi là nêu đích danh
    table = long_doc.sheets[0].tables[0]
    rows = exact_cell_rows(table, f"Phòng Kế toán: lương của {SPECIAL_NAME}?")
    assert [table.rows[i][0] for i in rows] == [SPECIAL_NAME]
