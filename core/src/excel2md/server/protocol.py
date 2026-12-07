"""Khung tin nhắn JSON-RPC 2.0 kiểu LSP (Content-Length) và mã lỗi của máy chủ.

Mỗi tin nhắn: các dòng header kết thúc bằng "\\r\\n", một dòng trống, rồi đúng
Content-Length byte JSON (UTF-8). Tương thích vscode-jsonrpc (StreamMessageReader/Writer).
"""

from __future__ import annotations

import json
import logging
import threading
from typing import IO, Any

logger = logging.getLogger(__name__)

# Mã lỗi chuẩn JSON-RPC 2.0
PARSE_ERROR = -32700
INVALID_REQUEST = -32600
METHOD_NOT_FOUND = -32601
INVALID_PARAMS = -32602
INTERNAL_ERROR = -32603
# Mã lỗi riêng của ExcelMind (dải -32000..-32099 dành cho máy chủ)
FILE_NOT_FOUND = -32001
FILE_UNREADABLE = -32002
AI_ERROR = -32003
SERVER_SHUTTING_DOWN = -32004
FILE_WRITE_ERROR = -32005
# Trùng mã RequestCancelled của LSP để vscode-jsonrpc nhận ra request đã hủy
REQUEST_CANCELLED = -32800

# Header lớn bất thường thì coi là luồng hỏng
MAX_HEADER_LINE = 1024


class RpcError(Exception):
    """Lỗi trả về cho client dưới dạng đối tượng error của JSON-RPC."""

    def __init__(self, code: int, message: str, data: Any = None) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.data = data

    def to_dict(self) -> dict[str, Any]:
        error: dict[str, Any] = {"code": self.code, "message": self.message}
        if self.data is not None:
            error["data"] = self.data
        return error


class FramingError(Exception):
    """Header của tin nhắn không hợp lệ (thiếu hoặc sai Content-Length)."""


def read_message(stream: IO[bytes]) -> bytes | None:
    """Đọc phần thân (bytes) của một tin nhắn; None khi hết luồng (EOF).

    Header sai thì ném FramingError sau khi đã đọc hết khối header, để bên gọi có thể
    bỏ qua tin nhắn đó và đọc tiếp.
    """
    length: int | None = None
    saw_header = False
    while True:
        line = stream.readline(MAX_HEADER_LINE + 1)
        if not line:
            if saw_header:
                logger.warning("Luồng vào kết thúc giữa chừng phần header")
            return None
        if len(line) > MAX_HEADER_LINE:
            raise FramingError("Dòng header quá dài.")
        text = line.decode("ascii", errors="replace").strip()
        if not text:
            if not saw_header:
                continue  # dòng trống thừa giữa các tin nhắn
            break
        saw_header = True
        name, sep, value = text.partition(":")
        if sep and name.strip().lower() == "content-length":
            try:
                length = int(value.strip())
            except ValueError:
                length = None
    if length is None or length < 0:
        raise FramingError("Thiếu hoặc sai header Content-Length.")
    body = stream.read(length)
    if len(body) < length:
        logger.warning("Luồng vào kết thúc giữa chừng phần thân tin nhắn")
        return None
    return body


def encode_message(message: dict[str, Any]) -> bytes:
    """Đóng khung một tin nhắn: header Content-Length + JSON UTF-8."""
    body = json.dumps(message, ensure_ascii=False, default=str).encode("utf-8")
    header = f"Content-Length: {len(body)}\r\n\r\n".encode("ascii")
    return header + body


class MessageWriter:
    """Ghi tin nhắn ra luồng nhị phân; có khóa vì nhiều luồng xử lý cùng ghi."""

    def __init__(self, stream: IO[bytes]) -> None:
        self._stream = stream
        self._lock = threading.Lock()

    def __call__(self, message: dict[str, Any]) -> None:
        data = encode_message(message)
        with self._lock:
            try:
                self._stream.write(data)
                self._stream.flush()
            except (OSError, ValueError):
                # Client đã đóng luồng: không còn ai nhận, chỉ ghi log
                logger.debug("Không ghi được tin nhắn ra stdout", exc_info=True)
