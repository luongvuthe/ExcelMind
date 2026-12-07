"""Máy chủ JSON-RPC 2.0 qua stdio cho VS Code extension (P8). Đặc tả: docs/RPC.md.

Dùng: serve() (lệnh `excel2md serve`); Server để test trong tiến trình.
"""

from __future__ import annotations

from .app import Server, serve
from .cache import DocumentCache
from .methods import METHODS, RequestContext, ServerState
from .protocol import RpcError, encode_message, read_message

__all__ = [
    "METHODS",
    "DocumentCache",
    "RequestContext",
    "RpcError",
    "Server",
    "ServerState",
    "encode_message",
    "read_message",
    "serve",
]
