"""Máy chủ JSON-RPC 2.0 trên stdin/stdout (khung Content-Length như LSP).

- Luồng chính đọc tin nhắn; mỗi request chạy ở một luồng riêng (daemon) nên ask dài không
  chặn ping/convert. Mọi tin nhắn ra stdout đi qua MessageWriter (có khóa).
- $/cancelRequest: trả lỗi REQUEST_CANCELLED ngay; luồng đang chạy dừng ở điểm kiểm tra gần
  nhất (sau mỗi lần gọi công cụ, mỗi đoạn stream) và kết quả muộn bị bỏ. Lời gọi HTTP đang chờ
  model không cắt ngang được.
- shutdown: từ chối request mới, trả null; notification exit: thoát (mã 0 nếu đã shutdown).
- Log chỉ ra stderr; stdout của tiến trình được chuyển sang stderr để thư viện lỡ print
  không làm hỏng luồng tin nhắn.
"""

from __future__ import annotations

import json
import logging
import os
import sys
import threading
from collections.abc import Callable
from typing import IO, Any

from excel2md.ai import AIError
from excel2md.ai.config import import_litellm, load_env
from excel2md.reader import ReaderError

from .methods import METHODS, RequestCancelled, RequestContext, ServerState
from .protocol import (
    AI_ERROR,
    FILE_UNREADABLE,
    INTERNAL_ERROR,
    INVALID_REQUEST,
    METHOD_NOT_FOUND,
    PARSE_ERROR,
    REQUEST_CANCELLED,
    SERVER_SHUTTING_DOWN,
    FramingError,
    MessageWriter,
    RpcError,
    read_message,
)

logger = logging.getLogger(__name__)

CANCELLED_MESSAGE = "Yêu cầu đã bị hủy."

Write = Callable[[dict[str, Any]], None]


class _Pending:
    """Request đang chạy: ngữ cảnh + cờ đã trả lời (mỗi request chỉ trả lời đúng một lần)."""

    def __init__(self, ctx: RequestContext) -> None:
        self.ctx = ctx
        self.responded = False


def error_from_exception(exc: BaseException) -> RpcError:
    """Đổi ngoại lệ của handler thành RpcError; không để lộ traceback/nội dung lỗi gốc."""
    if isinstance(exc, RpcError):
        return exc
    if isinstance(exc, RequestCancelled):
        return RpcError(REQUEST_CANCELLED, CANCELLED_MESSAGE)
    if isinstance(exc, ReaderError):
        return RpcError(FILE_UNREADABLE, str(exc))
    if isinstance(exc, AIError):
        data = {"kind": exc.kind} if exc.kind else None
        return RpcError(AI_ERROR, str(exc), data)
    return RpcError(INTERNAL_ERROR, f"Lỗi nội bộ máy chủ ({type(exc).__name__}).")


class Server:
    """Logic máy chủ, độc lập với stdin/stdout để test trong tiến trình.

    write(message) ghi một tin nhắn (dict) ra client; handle(message) xử lý một tin nhắn đã
    giải mã. Request chạy ở luồng riêng; join() chờ mọi luồng xong (dùng trong test).
    """

    def __init__(self, write: Write, state: ServerState | None = None) -> None:
        self._write = write
        self.state = state or ServerState()
        self._pending: dict[Any, _Pending] = {}
        self._lock = threading.Lock()
        self._threads: list[threading.Thread] = []
        self.exit_requested = threading.Event()

    # ------------------------------------------------------------ gửi tin nhắn

    def notify(self, method: str, params: dict[str, Any]) -> None:
        self._write({"jsonrpc": "2.0", "method": method, "params": params})

    def _respond(self, msg_id: Any, result: Any = None, error: RpcError | None = None):
        message: dict[str, Any] = {"jsonrpc": "2.0", "id": msg_id}
        if error is not None:
            message["error"] = error.to_dict()
        else:
            message["result"] = result
        self._write(message)

    def _finish(self, msg_id: Any, result: Any = None, error: RpcError | None = None):
        """Trả lời request nếu chưa trả lời (request đã hủy thì bỏ kết quả muộn)."""
        with self._lock:
            pending = self._pending.pop(msg_id, None)
            if pending is None or pending.responded:
                return
            pending.responded = True
        self._respond(msg_id, result, error)

    # ------------------------------------------------------------ nhận tin nhắn

    def handle_bytes(self, body: bytes) -> None:
        """Xử lý phần thân một tin nhắn (bytes JSON)."""
        try:
            message = json.loads(body.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            self._respond(
                None, error=RpcError(PARSE_ERROR, "Tin nhắn không phải JSON hợp lệ.")
            )
            return
        self.handle(message)

    def handle(self, message: Any) -> None:
        """Xử lý một tin nhắn đã giải mã JSON (request, notification hoặc response)."""
        if isinstance(message, list):
            self._respond(
                None,
                error=RpcError(
                    INVALID_REQUEST, "Máy chủ không hỗ trợ gửi theo lô (batch)."
                ),
            )
            return
        if not isinstance(message, dict) or message.get("jsonrpc") != "2.0":
            msg_id = message.get("id") if isinstance(message, dict) else None
            self._respond(
                msg_id,
                error=RpcError(INVALID_REQUEST, "Tin nhắn JSON-RPC 2.0 không hợp lệ."),
            )
            return
        method = message.get("method")
        has_id = "id" in message
        if method is None:
            # Response cho request do máy chủ gửi: máy chủ không gửi request nên bỏ qua
            return
        if not isinstance(method, str):
            if has_id:
                self._respond(
                    message["id"],
                    error=RpcError(INVALID_REQUEST, "Trường method phải là chuỗi."),
                )
            return
        if not has_id:
            self._handle_notification(method, message.get("params"))
            return
        self._handle_request(message["id"], method, message.get("params"))

    def _handle_notification(self, method: str, params: Any) -> None:
        if method == "$/cancelRequest":
            msg_id = params.get("id") if isinstance(params, dict) else None
            self.cancel(msg_id)
        elif method == "exit":
            self.exit_requested.set()
        elif not method.startswith("$/"):
            logger.info("Bỏ qua notification không hỗ trợ: %s", method)

    def cancel(self, msg_id: Any) -> None:
        """Hủy request đang chạy: đặt cờ hủy và trả lỗi REQUEST_CANCELLED ngay."""
        with self._lock:
            pending = self._pending.get(msg_id)
            if pending is None:
                return  # đã xong hoặc không tồn tại: bỏ qua theo chuẩn LSP
            pending.ctx.cancelled.set()
        logger.info("Hủy request %s", msg_id)
        self._finish(msg_id, error=RpcError(REQUEST_CANCELLED, CANCELLED_MESSAGE))

    def _handle_request(self, msg_id: Any, method: str, params: Any) -> None:
        if not (msg_id is None or isinstance(msg_id, (str, int))) or isinstance(
            msg_id, bool
        ):
            self._respond(
                None, error=RpcError(INVALID_REQUEST, "id phải là số hoặc chuỗi.")
            )
            return
        handler = METHODS.get(method)
        if handler is None:
            self._respond(
                msg_id, error=RpcError(METHOD_NOT_FOUND, f"Không có method '{method}'.")
            )
            return
        if self.state.shutting_down.is_set():
            self._respond(
                msg_id,
                error=RpcError(
                    SERVER_SHUTTING_DOWN, "Máy chủ đang tắt, không nhận yêu cầu mới."
                ),
            )
            return
        if method == "shutdown":
            # Đặt cờ ngay (trước khi đọc tin nhắn tiếp theo) để request sau bị từ chối
            self.state.shutting_down.set()
        ctx = RequestContext(id=msg_id, notify=self.notify)
        with self._lock:
            if msg_id in self._pending:
                self._respond(
                    msg_id,
                    error=RpcError(INVALID_REQUEST, f"id {msg_id!r} đang được dùng."),
                )
                return
            self._pending[msg_id] = _Pending(ctx)
        thread = threading.Thread(
            target=self._run,
            args=(handler, msg_id, params, ctx),
            name=f"rpc-{method}-{msg_id}",
            daemon=True,
        )
        with self._lock:
            self._threads = [t for t in self._threads if t.is_alive()]
            self._threads.append(thread)
        thread.start()

    def _run(
        self, handler: Callable, msg_id: Any, params: Any, ctx: RequestContext
    ) -> None:
        try:
            ctx.check()
            result = handler(self.state, params, ctx)
        except BaseException as exc:
            error = error_from_exception(exc)
            if error.code == INTERNAL_ERROR:
                logger.error("Lỗi khi xử lý request %s: %s", msg_id, type(exc).__name__)
                logger.debug("Chi tiết lỗi", exc_info=True)
            self._finish(msg_id, error=error)
            return
        if ctx.cancelled.is_set():
            self._finish(msg_id, error=RpcError(REQUEST_CANCELLED, CANCELLED_MESSAGE))
            return
        self._finish(msg_id, result=result)

    def join(self, timeout: float = 10.0) -> None:
        """Chờ mọi request đang chạy xong (dùng trong test)."""
        with self._lock:
            threads = list(self._threads)
        for t in threads:
            t.join(timeout)


# ------------------------------------------------------------ chạy trên stdio


def preload_litellm() -> threading.Thread:
    """Import litellm ở luồng nền (mất ~10 giây) để câu hỏi đầu tiên không phải chờ."""

    def run() -> None:
        try:
            import_litellm()
            logger.info("Đã nạp sẵn litellm")
        except Exception:
            logger.warning("Không nạp sẵn được litellm", exc_info=True)

    thread = threading.Thread(target=run, name="preload-litellm", daemon=True)
    thread.start()
    return thread


def _protocol_streams() -> tuple[IO[bytes], IO[bytes]]:
    """Luồng nhị phân cho giao thức; chuyển fd 1 (stdout) sang stderr để mọi print lạc chỗ
    (kể cả từ thư viện C) không chen vào luồng tin nhắn."""
    sys.stdout.flush()
    try:
        proto_fd = os.dup(sys.stdout.fileno())
        os.dup2(sys.stderr.fileno(), sys.stdout.fileno())
        out: IO[bytes] = os.fdopen(proto_fd, "wb", buffering=0)
    except (OSError, ValueError, AttributeError):
        out = sys.stdout.buffer
    sys.stdout = sys.stderr
    return sys.stdin.buffer, out


def serve(
    reader: IO[bytes] | None = None,
    writer: IO[bytes] | None = None,
    preload: bool = True,
) -> int:
    """Chạy máy chủ đến khi nhận exit hoặc hết luồng vào. Trả mã thoát (0 nếu đã shutdown)."""
    if reader is None or writer is None:
        reader, writer = _protocol_streams()
    load_env()
    if preload:
        preload_litellm()
    server = Server(MessageWriter(writer))
    logger.info("Máy chủ JSON-RPC excel2md đã sẵn sàng")
    while not server.exit_requested.is_set():
        try:
            body = read_message(reader)
        except FramingError as e:
            logger.warning("Bỏ qua tin nhắn: %s", e)
            continue
        except (OSError, ValueError):
            logger.debug("Lỗi đọc stdin", exc_info=True)
            break
        if body is None:
            logger.info("stdin đã đóng, dừng máy chủ")
            break
        server.handle_bytes(body)
    return 0 if server.state.shutting_down.is_set() else 1
