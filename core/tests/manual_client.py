"""Client thử máy chủ JSON-RPC bằng tay (KHÔNG phải test tự động: ask gọi model thật, tốn hạn mức).

Chạy (trong core/):
    uv run python tests/manual_client.py [file] [--question "..."] [--model M] [--no-tools]
                                         [--no-ask] [--sheet TÊN]
Mặc định file là tests/fixtures/totals.xlsx. Script bật `excel2md serve`, gửi lần lượt
ping, convert, get_sheet_grid, ask (trừ khi --no-ask), một request lỗi, rồi shutdown + exit;
in mọi tin nhắn nhận được. Markdown ghi vào thư mục tạm.
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

from excel2md.server import encode_message, read_message

FIXTURES = Path(__file__).parent / "fixtures"


class RpcClient:
    def __init__(self) -> None:
        # stderr của máy chủ (log) hiện thẳng ra màn hình
        self.proc = subprocess.Popen(
            [sys.executable, "-m", "excel2md.cli", "serve"],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
        )
        self._next = 0

    def _send(self, message: dict[str, Any]) -> None:
        assert self.proc.stdin is not None
        self.proc.stdin.write(encode_message(message))
        self.proc.stdin.flush()

    def notify(self, method: str, params: Any = None) -> None:
        self._send({"jsonrpc": "2.0", "method": method, "params": params})

    def request(self, method: str, params: Any = None) -> dict[str, Any]:
        """Gửi request, in các notification nhận được trong lúc chờ, trả response."""
        self._next += 1
        msg_id = self._next
        started = time.perf_counter()
        self._send({"jsonrpc": "2.0", "id": msg_id, "method": method, "params": params})
        print(f"\n>>> {method} {json.dumps(params, ensure_ascii=False)}")
        while True:
            assert self.proc.stdout is not None
            body = read_message(self.proc.stdout)
            if body is None:
                raise RuntimeError("Máy chủ đã đóng stdout.")
            message = json.loads(body)
            if "method" in message:
                if message["method"] == "ask/chunk":
                    print(message["params"]["text"], end="", flush=True)
                else:
                    print(f"<<< [{message['method']}] {_dump(message['params'])}")
                continue
            if message.get("id") == msg_id:
                print(f"\n<<< ({time.perf_counter() - started:.1f} s) {_dump(message)}")
                return message
            print(f"<<< (response khác) {_dump(message)}")

    def close(self) -> int:
        self.request("shutdown")
        self.notify("exit")
        return self.proc.wait(30)


def _dump(obj: Any, limit: int = 3000) -> str:
    text = json.dumps(obj, ensure_ascii=False, indent=2)
    return text if len(text) <= limit else text[:limit] + "\n…(đã cắt)"


def main() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("file", nargs="?", default=str(FIXTURES / "totals.xlsx"))
    parser.add_argument(
        "--question", default="Tổng lương cơ bản của mọi người là bao nhiêu?"
    )
    parser.add_argument("--model", default=None)
    parser.add_argument("--no-tools", action="store_true")
    parser.add_argument("--no-ask", action="store_true")
    parser.add_argument("--sheet", default=None)
    args = parser.parse_args()
    path = str(Path(args.file).resolve())

    client = RpcClient()
    try:
        client.request("ping")
        with tempfile.TemporaryDirectory() as tmp:
            client.request("convert", {"path": path, "out": tmp})
            client.request("convert", {"path": path, "out": tmp})  # lần 2: cached
        grid = client.request(
            "get_sheet_grid",
            {"path": path, "sheet": args.sheet, "max_rows": 10, "max_cols": 8},
        )
        if "result" in grid:
            print(f"(lưới: {len(grid['result']['cells'])} ô)")
        client.request("convert", {"path": path + ".khong_co"})
        if not args.no_ask:
            params: dict[str, Any] = {
                "path": path,
                "question": args.question,
                "tools": not args.no_tools,
            }
            if args.model:
                params["model"] = args.model
            client.request("ask", params)
    finally:
        code = client.close()
        print(f"\nMáy chủ thoát với mã {code}")


if __name__ == "__main__":
    main()
