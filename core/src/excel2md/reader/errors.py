"""Lỗi của bước đọc file và các hàm nhận diện nội dung file."""

from __future__ import annotations

from pathlib import Path

# Chữ ký đầu file
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # .xls cũ, hoặc .xlsx đã đặt mật khẩu
ZIP_MAGIC = b"PK\x03\x04"  # .xlsx/.xlsm

# Tên stream (UTF-16LE) mà Excel tạo khi mã hóa file .xlsx bằng mật khẩu
_ENCRYPTION_MARKERS = (
    "EncryptionInfo".encode("utf-16-le"),
    "EncryptedPackage".encode("utf-16-le"),
)


class ReaderError(Exception):
    """Lỗi đọc file, thông báo bằng tiếng Việt để hiển thị thẳng cho người dùng."""


def read_magic(path: Path, size: int = 8) -> bytes:
    with path.open("rb") as f:
        return f.read(size)


def is_ole(path: Path) -> bool:
    return read_magic(path) == OLE_MAGIC


def is_encrypted_ooxml(path: Path) -> bool:
    """File OLE chứa stream EncryptionInfo/EncryptedPackage là .xlsx có mật khẩu."""
    if not is_ole(path):
        return False
    data = path.read_bytes()
    return any(marker in data for marker in _ENCRYPTION_MARKERS)


def password_error(path: Path) -> ReaderError:
    return ReaderError(
        f"File '{path.name}' được bảo vệ bằng mật khẩu. "
        "Hãy mở bằng Excel, gỡ mật khẩu (File > Info > Protect Workbook) rồi lưu lại."
    )


def corrupt_error(path: Path, kind: str) -> ReaderError:
    return ReaderError(
        f"Không đọc được file '{path.name}': file bị hỏng hoặc không phải file {kind} hợp lệ."
    )
