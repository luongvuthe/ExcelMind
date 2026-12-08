"""Test máy chủ JSON-RPC (P8): khung tin nhắn, các method, lỗi, hủy, cache, shutdown.

Logic máy chủ chạy trong tiến trình với LiteLLM giả (không gọi model thật); một nhóm test chạy
`excel2md serve` bằng subprocess để kiểm tra khung tin nhắn trên stdin/stdout thật.
"""

from __future__ import annotations

import io
import json
import os
import subprocess
import sys
import threading
import time
from collections.abc import Callable
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest
from test_ai import AuthenticationError, FakeLiteLLM

from excel2md.ai.config import MODEL_ENV
from excel2md.server import METHODS, Server, encode_message, read_message
from excel2md.server.app import serve
from excel2md.server.grid import format_number
from excel2md.server.protocol import (
    AI_ERROR,
    FILE_NOT_FOUND,
    FILE_UNREADABLE,
    FILE_WRITE_ERROR,
    INTERNAL_ERROR,
    INVALID_PARAMS,
    INVALID_REQUEST,
    METHOD_NOT_FOUND,
    PARSE_ERROR,
    REQUEST_CANCELLED,
    SERVER_SHUTTING_DOWN,
    FramingError,
)

FIXTURES = Path(__file__).parent / "fixtures"
CORE = Path(__file__).parent.parent
MODEL = "gemini/test-model"
TIMEOUT = 10.0


# ------------------------------------------------------------ hạ tầng test


class Sink:
    """Thay stdout: nhận tin nhắn máy chủ gửi, chờ được tin nhắn theo điều kiện."""

    def __init__(self) -> None:
        self.messages: list[dict[str, Any]] = []
        self._cond = threading.Condition()

    def __call__(self, message: dict[str, Any]) -> None:
        # Đi qua JSON để chắc kết quả tuần tự hóa được như trên stdout thật
        data = json.loads(encode_message(message).split(b"\r\n\r\n", 1)[1])
        with self._cond:
            self.messages.append(data)
            self._cond.notify_all()

    def wait_for(
        self, pred: Callable[[dict[str, Any]], bool], timeout: float = TIMEOUT
    ) -> dict[str, Any]:
        deadline = time.monotonic() + timeout
        with self._cond:
            while True:
                for m in self.messages:
                    if pred(m):
                        return m
                left = deadline - time.monotonic()
                if left <= 0:
                    raise AssertionError(f"Không nhận được tin nhắn: {self.messages}")
                self._cond.wait(left)

    def response(self, msg_id: Any) -> dict[str, Any]:
        return self.wait_for(lambda m: m.get("id") == msg_id and "method" not in m)

    def notifications(self, method: str) -> list[dict[str, Any]]:
        with self._cond:
            return [m for m in self.messages if m.get("method") == method]


class Client:
    """Server trong tiến trình + Sink; request() gửi và chờ response."""

    def __init__(self) -> None:
        self.sink = Sink()
        self.server = Server(self.sink)
        self._next = 0

    def send(self, method: str, params: Any = None, msg_id: Any = None) -> Any:
        if msg_id is None:
            self._next += 1
            msg_id = self._next
        message: dict[str, Any] = {"jsonrpc": "2.0", "id": msg_id, "method": method}
        if params is not None:
            message["params"] = params
        self.server.handle(message)
        return msg_id

    def request(self, method: str, params: Any = None) -> dict[str, Any]:
        return self.sink.response(self.send(method, params))

    def notify(self, method: str, params: Any = None) -> None:
        self.server.handle({"jsonrpc": "2.0", "method": method, "params": params})


@pytest.fixture
def client() -> Client:
    c = Client()
    yield c
    c.server.join()


@pytest.fixture
def no_dotenv(monkeypatch: pytest.MonkeyPatch) -> None:
    """Không đọc file .env thật của người dùng (có thể chứa model/key)."""
    monkeypatch.setattr("excel2md.ai.config.find_dotenv", lambda **_: "")


def _tool_response(content: str | None = None, args: dict | None = None) -> Any:
    calls = None
    if args is not None:
        calls = [
            SimpleNamespace(
                id="c0",
                function=SimpleNamespace(
                    name="query_table", arguments=json.dumps(args)
                ),
            )
        ]
    message = SimpleNamespace(content=content, tool_calls=calls)
    usage = SimpleNamespace(prompt_tokens=100, completion_tokens=10)
    return SimpleNamespace(choices=[SimpleNamespace(message=message)], usage=usage)


class ToolLiteLLM(FakeLiteLLM):
    """LiteLLM giả có kịch bản: lượt gọi có tools lấy lần lượt từ script; gate chặn lượt thứ
    gate_at (đếm từ 0) đến khi được mở, để test hủy request đang chạy."""

    def __init__(self, script: list[Any]) -> None:
        super().__init__()
        self.script = list(script)
        self.gate = threading.Event()
        self.gate_at: int | None = None
        self.waiting = threading.Event()

    def completion(self, **kwargs: Any) -> Any:
        if self.error is not None or "tools" not in kwargs:
            return super().completion(**kwargs)
        n = len(self.calls)
        self.calls.append(kwargs)
        if n == self.gate_at:
            self.waiting.set()
            assert self.gate.wait(TIMEOUT)
        return self.script.pop(0)


@pytest.fixture
def fake_litellm(monkeypatch: pytest.MonkeyPatch, no_dotenv: None) -> FakeLiteLLM:
    fake = FakeLiteLLM()
    monkeypatch.setitem(sys.modules, "litellm", fake)
    return fake


def _install(monkeypatch: pytest.MonkeyPatch, fake: FakeLiteLLM) -> None:
    monkeypatch.setattr("excel2md.ai.config.find_dotenv", lambda **_: "")
    monkeypatch.setitem(sys.modules, "litellm", fake)


# ------------------------------------------------------------ khung tin nhắn


def test_frame_roundtrip_utf8_and_multiple_messages() -> None:
    a = {
        "jsonrpc": "2.0",
        "id": 1,
        "method": "ask",
        "params": {"question": "Tổng lương?"},
    }
    b = {"jsonrpc": "2.0", "method": "exit"}
    data = encode_message(a)
    header, body = data.split(b"\r\n\r\n", 1)
    assert header == f"Content-Length: {len(body)}".encode()
    assert len(body) > len(json.dumps(a, ensure_ascii=False))  # độ dài tính theo byte
    stream = io.BytesIO(
        b"\r\n"
        + data
        + b"Content-Type: application/vscode-jsonrpc; charset=utf-8\r\n"
        + encode_message(b)
    )
    assert json.loads(read_message(stream)) == a
    assert json.loads(read_message(stream)) == b
    assert read_message(stream) is None


def test_frame_errors() -> None:
    with pytest.raises(FramingError):
        read_message(io.BytesIO(b"X-Foo: 1\r\n\r\n{}"))
    with pytest.raises(FramingError):
        read_message(io.BytesIO(b"Content-Length: abc\r\n\r\n{}"))
    # Thân ngắn hơn Content-Length: coi như hết luồng
    assert read_message(io.BytesIO(b"Content-Length: 50\r\n\r\n{}")) is None
    assert read_message(io.BytesIO(b"")) is None


# ------------------------------------------------------------ ping, convert, lỗi chung


def test_ping(client: Client) -> None:
    result = client.request("ping")["result"]
    assert result["name"] == "excel2md" and result["version"]


def test_convert_writes_markdown_and_uses_cache(client: Client, tmp_path: Path) -> None:
    src = tmp_path / "totals.xlsx"
    src.write_bytes((FIXTURES / "totals.xlsx").read_bytes())
    out = tmp_path / "out"
    r1 = client.request("convert", {"path": str(src), "out": str(out)})["result"]
    md = Path(r1["markdown_path"])
    assert md == (out / "totals.md").resolve() and md.is_file()
    assert "# Sheet: Lương tháng 11" in md.read_text(encoding="utf-8")
    assert r1["summary"] == {"sheets": 1, "tables": 1, "rows": 5}
    assert r1["warnings"] and "công thức" in r1["warnings"][0]
    assert r1["cached"] is False

    r2 = client.request("convert", {"path": str(src)})["result"]
    assert r2["cached"] is True
    assert Path(r2["markdown_path"]) == src.with_suffix(".md").resolve()
    assert client.server.state.cache.reads == 1

    # File đổi (mtime mới) thì đọc lại
    st = src.stat()
    os.utime(src, ns=(st.st_atime_ns, st.st_mtime_ns + 5_000_000_000))
    r3 = client.request("convert", {"path": str(src)})["result"]
    assert r3["cached"] is False and client.server.state.cache.reads == 2

    # Tùy chọn khác -> Document khác, nhưng không đọc lại file
    r4 = client.request(
        "convert",
        {"path": str(src), "options": {"include_formulas": True, "max_rows": 3}},
    )["result"]
    assert r4["cached"] is False and client.server.state.cache.reads == 2
    assert "=C2+D2" in Path(r4["markdown_path"]).read_text(encoding="utf-8")


def test_convert_errors(client: Client, tmp_path: Path) -> None:
    missing = client.request("convert", {"path": str(tmp_path / "khong_co.xlsx")})
    assert missing["error"]["code"] == FILE_NOT_FOUND
    assert "Không tìm thấy" in missing["error"]["message"]

    bad = tmp_path / "hong.xlsx"
    bad.write_bytes(b"day khong phai file excel")
    broken = client.request("convert", {"path": str(bad)})
    assert broken["error"]["code"] == FILE_UNREADABLE
    assert "hong.xlsx" in broken["error"]["message"]

    for params in (None, {"path": 5}, {"path": "  "}, [str(bad)]):
        resp = client.request("convert", params)
        assert resp["error"]["code"] == INVALID_PARAMS
    opt = client.request(
        "convert",
        {"path": str(FIXTURES / "simple.xlsx"), "options": {"max_rows": 0}},
    )
    assert opt["error"]["code"] == INVALID_PARAMS


def test_convert_does_not_overwrite_user_markdown(client: Client, tmp_path: Path) -> None:
    src = tmp_path / "totals.xlsx"
    src.write_bytes((FIXTURES / "totals.xlsx").read_bytes())
    mine = tmp_path / "totals.md"
    mine.write_text("# Ghi chép của tôi\n", encoding="utf-8")
    resp = client.request("convert", {"path": str(src)})
    assert resp["error"]["code"] == FILE_WRITE_ERROR
    assert "không ghi đè" in resp["error"]["message"]
    assert mine.read_text(encoding="utf-8") == "# Ghi chép của tôi\n"

    # Front matter không có 'source:' cũng không phải của excel2md
    mine.write_text("---\ntitle: x\n---\nsource: y\n", encoding="utf-8")
    resp = client.request("convert", {"path": str(src)})
    assert resp["error"]["code"] == FILE_WRITE_ERROR

    # File do excel2md tạo thì ghi đè bình thường
    mine.unlink()
    first = client.request("convert", {"path": str(src)})["result"]
    second = client.request("convert", {"path": str(src)})["result"]
    assert first["markdown_path"] == second["markdown_path"]


def test_protocol_errors_do_not_crash(client: Client) -> None:
    assert client.request("khong_co")["error"]["code"] == METHOD_NOT_FOUND
    client.server.handle_bytes(b"{khong phai json")
    parse = client.sink.wait_for(
        lambda m: m.get("error", {}).get("code") == PARSE_ERROR
    )
    assert parse["id"] is None
    client.server.handle({"id": 7, "method": "ping"})  # thiếu jsonrpc
    assert client.sink.response(7)["error"]["code"] == INVALID_REQUEST
    client.server.handle([{"jsonrpc": "2.0", "id": 8, "method": "ping"}])
    assert client.sink.wait_for(
        lambda m: "batch" in m.get("error", {}).get("message", "")
    )
    # Response và notification lạ bị bỏ qua, không trả lời
    n = len(client.sink.messages)
    client.server.handle({"jsonrpc": "2.0", "id": 99, "result": None})
    client.notify("khong_ho_tro", {})
    client.notify("$/setTrace", {"value": "off"})
    assert len(client.sink.messages) == n
    assert "result" in client.request("ping")


def test_handler_crash_returns_internal_error(
    client: Client, monkeypatch: pytest.MonkeyPatch
) -> None:
    def boom(state: Any, params: Any, ctx: Any) -> None:
        raise ZeroDivisionError("bí mật sk-123")

    monkeypatch.setitem(METHODS, "boom", boom)
    error = client.request("boom")["error"]
    assert error["code"] == INTERNAL_ERROR
    assert "ZeroDivisionError" in error["message"] and "sk-123" not in error["message"]
    assert "result" in client.request("ping")


# ------------------------------------------------------------ ask


def test_ask_with_tools_sends_progress(
    client: Client, monkeypatch: pytest.MonkeyPatch
) -> None:
    fake = ToolLiteLLM(
        [
            _tool_response(args={"aggregate": {"op": "count"}}),
            _tool_response("Có 4 nhân viên (Sheet Lương tháng 11, dòng 2-5)."),
        ]
    )
    _install(monkeypatch, fake)
    msg_id = client.send(
        "ask",
        {
            "path": str(FIXTURES / "totals.xlsx"),
            "question": "Có bao nhiêu nhân viên?",
            "model": MODEL,
            "history": [],
        },
    )
    result = client.sink.response(msg_id)["result"]
    assert result["text"].startswith("Có 4 nhân viên")
    assert result["model"] == MODEL
    assert result["input_tokens"] == 200 and result["output_tokens"] == 20
    assert result["elapsed"] >= 0
    assert result["context"]["truncated"] is False and result["context"]["tokens"] > 0
    assert len(result["tool_calls"]) == 1
    assert result["tool_calls"][0]["args"] == {"aggregate": {"op": "count"}}
    assert result["tool_calls"][0]["result"]["value"] == 4

    progress = client.sink.notifications("ask/progress")
    assert len(progress) == 1
    p = progress[0]["params"]
    assert p["request_id"] == msg_id and p["tool_call"]["result"]["value"] == 4
    assert fake.calls[0]["tools"][0]["function"]["name"] == "query_table"
    assert not client.sink.notifications("ask/chunk")


def test_ask_without_tools_streams_chunks(
    client: Client, fake_litellm: FakeLiteLLM
) -> None:
    msg_id = client.send(
        "ask",
        {
            "path": str(FIXTURES / "totals.xlsx"),
            "question": "Tổng lương?",
            "model": MODEL,
            "tools": False,
        },
    )
    result = client.sink.response(msg_id)["result"]
    chunks = client.sink.notifications("ask/chunk")
    assert len(chunks) > 1
    assert all(c["params"]["request_id"] == msg_id for c in chunks)
    assert "".join(c["params"]["text"] for c in chunks) == fake_litellm.reply
    assert result["text"] == fake_litellm.reply and result["tool_calls"] == []
    assert fake_litellm.calls[0]["stream"] is True


def test_ask_model_from_config(
    client: Client, fake_litellm: FakeLiteLLM, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv(MODEL_ENV, "gemini/env-model")
    params = {"path": str(FIXTURES / "totals.xlsx"), "question": "Tổng lương?"}
    result = client.request("ask", params | {"tools": False})["result"]
    assert result["model"] == "gemini/env-model"

    monkeypatch.delenv(MODEL_ENV)
    error = client.request("ask", params)["error"]
    assert error["code"] == AI_ERROR and MODEL_ENV in error["message"]


def test_ask_errors(client: Client, fake_litellm: FakeLiteLLM) -> None:
    path = str(FIXTURES / "totals.xlsx")
    fake_litellm.error = AuthenticationError("key sk-secret sai")
    error = client.request("ask", {"path": path, "question": "Hỏi?", "model": MODEL})[
        "error"
    ]
    assert error["code"] == AI_ERROR
    assert "API key" in error["message"] and "sk-secret" not in error["message"]
    assert error["data"] == {"kind": "auth"}
    fake_litellm.error = RuntimeError("x")
    other = client.request("ask", {"path": path, "question": "Hỏi?", "model": MODEL})
    assert other["error"]["code"] == AI_ERROR and "data" not in other["error"]
    fake_litellm.error = None

    empty = client.request("ask", {"path": path, "question": " ", "model": MODEL})
    assert empty["error"]["code"] == INVALID_PARAMS
    bad = client.request("ask", {"path": path, "question": "Hỏi?", "tools": "yes"})
    assert bad["error"]["code"] == INVALID_PARAMS
    assert (
        client.request("ask", {"path": "x.xlsx", "question": "?"})["error"]["code"]
        == FILE_NOT_FOUND
    )
    assert "result" in client.request("ping")


def test_ask_passes_history(client: Client, fake_litellm: FakeLiteLLM) -> None:
    path = str(FIXTURES / "totals.xlsx")
    history = [{"question": "Tổng lương?", "answer": "55.000.000"}]
    params = {"path": path, "question": "Còn TB?", "model": MODEL, "tools": False}
    assert "result" in client.request("ask", params | {"history": history})
    roles = [m["role"] for m in fake_litellm.calls[-1]["messages"]]
    assert roles == ["system", "user", "assistant", "user"]

    for bad in (["x"], [{"question": "a"}], [{"question": 1, "answer": "b"}], "x"):
        error = client.request("ask", params | {"history": bad})["error"]
        assert error["code"] == INVALID_PARAMS


def test_ai_status(
    client: Client, fake_litellm: FakeLiteLLM, monkeypatch: pytest.MonkeyPatch
) -> None:
    replies: dict[str, Any] = {}
    fake_litellm.validate_environment = lambda model: replies[model]  # type: ignore[attr-defined]
    replies["gemini/a"] = {"keys_in_environment": True, "missing_keys": []}
    replies["gemini/b"] = {
        "keys_in_environment": False,
        "missing_keys": ["GEMINI_API_KEY"],
    }
    replies["ollama/c"] = {
        "keys_in_environment": False,
        "missing_keys": ["OLLAMA_API_BASE"],
    }

    def status(model: str) -> dict[str, Any]:
        return client.request("ai_status", {"model": model})["result"]

    assert status("gemini/a") == {
        "model": "gemini/a",
        "has_key": True,
        "missing_keys": [],
    }
    assert status("gemini/b")["has_key"] is False
    assert status("gemini/b")["missing_keys"] == ["GEMINI_API_KEY"]
    assert status("ollama/c")["has_key"] is None
    # lỗi khi kiểm tra: không biết
    assert status("gemini/khong-co")["has_key"] is None
    # chưa chọn model
    monkeypatch.delenv(MODEL_ENV, raising=False)
    none = client.request("ai_status")["result"]
    assert (
        none["model"] is None
        and none["has_key"] is None
        and MODEL_ENV in none["message"]
    )


def test_cancel_running_ask_with_tools(
    client: Client, monkeypatch: pytest.MonkeyPatch
) -> None:
    fake = ToolLiteLLM(
        [
            _tool_response(args={"aggregate": {"op": "count"}}),
            _tool_response(args={"aggregate": {"op": "count"}}),
            _tool_response("Xong."),
        ]
    )
    fake.gate_at = 1  # lượt gọi model thứ 2 bị chặn
    _install(monkeypatch, fake)
    msg_id = client.send(
        "ask",
        {"path": str(FIXTURES / "totals.xlsx"), "question": "Đếm?", "model": MODEL},
    )
    assert fake.waiting.wait(TIMEOUT)
    # Trong lúc ask đang chờ model, ping vẫn được trả lời
    assert "result" in client.request("ping")

    client.notify("$/cancelRequest", {"id": msg_id})
    resp = client.sink.response(msg_id)
    assert resp["error"]["code"] == REQUEST_CANCELLED
    assert "hủy" in resp["error"]["message"]

    fake.gate.set()
    client.server.join()
    # Chỉ một response cho request đã hủy; không gửi thêm tiến độ sau khi hủy
    responses = [m for m in client.sink.messages if m.get("id") == msg_id]
    assert len(responses) == 1
    assert len(client.sink.notifications("ask/progress")) == 1
    # Vòng lặp dừng ở điểm kiểm tra sau lần gọi công cụ thứ 2, không gọi model lượt 3
    assert len(fake.calls) == 2
    # Hủy id không tồn tại hoặc đã xong: bỏ qua
    client.notify("$/cancelRequest", {"id": msg_id})
    client.notify("$/cancelRequest", {"id": 12345})
    assert len([m for m in client.sink.messages if m.get("id") == msg_id]) == 1


def test_cancel_streaming_ask(client: Client, monkeypatch: pytest.MonkeyPatch) -> None:
    gate = threading.Event()
    first_sent = threading.Event()

    class SlowStream(FakeLiteLLM):
        def _stream(self) -> Any:
            yield {"choices": [{"delta": {"content": "Phần 1 "}}]}
            first_sent.set()
            assert gate.wait(TIMEOUT)
            yield {"choices": [{"delta": {"content": "phần 2"}}]}

    fake = SlowStream()
    _install(monkeypatch, fake)
    msg_id = client.send(
        "ask",
        {
            "path": str(FIXTURES / "totals.xlsx"),
            "question": "Tổng?",
            "model": MODEL,
            "tools": False,
        },
    )
    client.sink.wait_for(lambda m: m.get("method") == "ask/chunk")
    assert first_sent.wait(TIMEOUT)
    client.notify("$/cancelRequest", {"id": msg_id})
    assert client.sink.response(msg_id)["error"]["code"] == REQUEST_CANCELLED
    gate.set()
    client.server.join()
    assert [c["params"]["text"] for c in client.sink.notifications("ask/chunk")] == [
        "Phần 1 "
    ]
    assert len([m for m in client.sink.messages if m.get("id") == msg_id]) == 1


# ------------------------------------------------------------ get_sheet_grid


def test_get_sheet_grid(client: Client) -> None:
    path = str(FIXTURES / "merged_header.xlsx")
    grid = client.request("get_sheet_grid", {"path": path, "sheet": "Bảng điểm"})[
        "result"
    ]
    assert grid["sheet"] == "Bảng điểm" and grid["hidden"] is False
    assert grid["n_rows"] == 7 and grid["n_cols"] == 6 and grid["truncated"] is False
    a1 = next(c for c in grid["cells"] if c["ref"] == "A1")
    assert a1 == {
        "row": 1,
        "col": 1,
        "ref": "A1",
        "value": "STT",
        "text": "STT",
        "type": "string",
    }
    assert {
        "ref": "A1:A2",
        "min_row": 1,
        "min_col": 1,
        "max_row": 2,
        "max_col": 1,
    } in grid["merged"]
    assert [r["kind"] for r in grid["regions"]] == ["TABLE"]
    assert grid["regions"][0]["ref"] == "A1:F7"
    assert grid["sheets"] == [{"name": "Bảng điểm", "hidden": False}]

    small = client.request(
        "get_sheet_grid", {"path": path, "sheet": 0, "max_rows": 2, "max_cols": 3}
    )["result"]
    assert small["truncated"] is True
    assert all(c["row"] <= 2 and c["col"] <= 3 for c in small["cells"])
    assert all(m["min_col"] <= 3 for m in small["merged"])


def test_get_sheet_grid_start_row(client: Client) -> None:
    path = str(FIXTURES / "merged_rows.xlsx")
    # Cửa sổ dòng 3-6: ô gộp A2:A4 (bắt đầu phía trên) và A5:A6 giao với cửa sổ
    grid = client.request(
        "get_sheet_grid", {"path": path, "start_row": 3, "max_rows": 4}
    )["result"]
    assert grid["start_row"] == 3 and grid["truncated"] is True
    # Dòng 3-6, cộng ô góc A2 của ô gộp A2:A4 (nằm phía trên cửa sổ)
    assert {c["row"] for c in grid["cells"]} == {2, 3, 4, 5, 6}
    assert [c["ref"] for c in grid["cells"] if c["row"] == 2] == ["A2"]
    assert [m["ref"] for m in grid["merged"]] == ["A2:A4", "A5:A6"]
    # Mặc định start_row = 1
    full = client.request("get_sheet_grid", {"path": path})["result"]
    assert full["start_row"] == 1 and full["truncated"] is False
    # Cửa sổ nằm sau dòng cuối: không có ô, vẫn trả thông tin sheet
    empty = client.request("get_sheet_grid", {"path": path, "start_row": 50})["result"]
    assert empty["cells"] == [] and empty["merged"] == [] and empty["n_rows"] == 10
    error = client.request("get_sheet_grid", {"path": path, "start_row": 0})["error"]
    assert error["code"] == INVALID_PARAMS


def test_get_sheet_grid_errors_and_hidden_sheets(client: Client) -> None:
    path = str(FIXTURES / "multi_sheet.xlsx")
    error = client.request("get_sheet_grid", {"path": path, "sheet": "Không có"})[
        "error"
    ]
    assert error["code"] == INVALID_PARAMS and error["data"]["sheets"]
    names = error["data"]["sheets"]
    # Lưới đọc cả sheet ẩn (webview tự quyết định có hiện hay không)
    grid = client.request("get_sheet_grid", {"path": path, "sheet": names[-1]})[
        "result"
    ]
    assert grid["sheet"] == names[-1]
    assert len(grid["sheets"]) == len(names)
    assert (
        client.request("get_sheet_grid", {"path": path, "sheet": 99})["error"]["code"]
        == INVALID_PARAMS
    )


def test_format_number_vn_style() -> None:
    assert format_number(1234567.5, "#,##0.00") == "1.234.567,50"
    assert format_number(1234567, "#,##0") == "1.234.567"
    assert format_number(0.125, "0.0%") == "12,5%"
    assert format_number(0.5, "0%") == "50%"
    assert format_number(-1500, '#,##0 "₫"') == "-1.500"
    assert format_number(3.0, "General") == "3"
    assert format_number(2.5, "General") == "2,5"
    assert format_number(12.346, "0.00;[Red]-0.00") == "12,35"


# ------------------------------------------------------------ shutdown/exit


def test_shutdown_rejects_new_requests(client: Client) -> None:
    assert client.request("shutdown") == {"jsonrpc": "2.0", "id": 1, "result": None}
    assert client.request("ping")["error"]["code"] == SERVER_SHUTTING_DOWN
    assert not client.server.exit_requested.is_set()
    client.notify("exit")
    assert client.server.exit_requested.is_set()


def _frames(*messages: dict[str, Any]) -> bytes:
    return b"".join(encode_message(m) for m in messages)


def _read_all(data: bytes) -> list[dict[str, Any]]:
    stream = io.BytesIO(data)
    out = []
    while (body := read_message(stream)) is not None:
        out.append(json.loads(body))
    return out


def test_serve_loop_in_process(no_dotenv: None) -> None:
    reader = io.BytesIO(
        _frames(
            {"jsonrpc": "2.0", "id": 1, "method": "ping"},
            {"jsonrpc": "2.0", "id": 2, "method": "shutdown"},
            {"jsonrpc": "2.0", "method": "exit"},
            {"jsonrpc": "2.0", "id": 3, "method": "ping"},  # sau exit: không xử lý
        )
    )
    writer = io.BytesIO()
    assert serve(reader, writer, preload=False) == 0
    # Chờ các luồng trả lời ghi xong
    deadline = time.monotonic() + TIMEOUT
    while len(_read_all(writer.getvalue())) < 2 and time.monotonic() < deadline:
        time.sleep(0.01)
    ids = sorted(m["id"] for m in _read_all(writer.getvalue()))
    assert ids == [1, 2]

    # Hết luồng vào mà chưa shutdown: mã thoát 1
    assert serve(io.BytesIO(b""), io.BytesIO(), preload=False) == 1


# ------------------------------------------------------------ subprocess


def _rpc_process(tmp_path: Path) -> subprocess.Popen[bytes]:
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    return subprocess.Popen(
        [sys.executable, "-m", "excel2md.cli", "serve", "--no-preload"],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        cwd=tmp_path,
        env=env,
    )


def test_subprocess_stdio_session(tmp_path: Path) -> None:
    proc = _rpc_process(tmp_path)
    assert proc.stdin is not None and proc.stdout is not None

    def call(msg_id: int, method: str, params: Any = None) -> dict[str, Any]:
        message: dict[str, Any] = {"jsonrpc": "2.0", "id": msg_id, "method": method}
        if params is not None:
            message["params"] = params
        proc.stdin.write(encode_message(message))
        proc.stdin.flush()
        body = read_message(proc.stdout)
        assert body is not None, proc.stderr.read().decode("utf-8", "replace")
        return json.loads(body)

    try:
        assert call(1, "ping")["result"]["name"] == "excel2md"
        out = tmp_path / "simple.md"
        conv = call(
            2, "convert", {"path": str(FIXTURES / "simple.xlsx"), "out": str(out)}
        )
        assert (
            conv["id"] == 2 and Path(conv["result"]["markdown_path"]) == out.resolve()
        )
        assert conv["result"]["summary"] == {"sheets": 1, "tables": 1, "rows": 8}
        assert out.read_text(encoding="utf-8").startswith("---")
        err = call(3, "convert", {"path": str(tmp_path / "khong_co.xlsx")})
        assert err["error"]["code"] == FILE_NOT_FOUND
        assert "Không tìm thấy" in err["error"]["message"]
        # Tin nhắn hỏng không làm sập máy chủ
        proc.stdin.write(b"Content-Length: 5\r\n\r\n{abc}")
        proc.stdin.flush()
        parse = json.loads(read_message(proc.stdout))
        assert parse["error"]["code"] == PARSE_ERROR
        assert call(4, "shutdown") == {"jsonrpc": "2.0", "id": 4, "result": None}
        proc.stdin.write(encode_message({"jsonrpc": "2.0", "method": "exit"}))
        proc.stdin.flush()
        assert proc.wait(TIMEOUT) == 0
        # stdout chỉ chứa tin nhắn đóng khung, không có chữ lạ
        assert proc.stdout.read() == b""
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait()
        for s in (proc.stdin, proc.stdout, proc.stderr):
            if s is not None:
                s.close()


def test_subprocess_exit_without_shutdown(tmp_path: Path) -> None:
    proc = _rpc_process(tmp_path)
    out, _ = proc.communicate(
        _frames({"jsonrpc": "2.0", "method": "exit"}), timeout=TIMEOUT * 3
    )
    assert proc.returncode == 1 and out == b""
