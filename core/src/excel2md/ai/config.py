"""Cấu hình hỏi đáp AI: model và ngân sách token, đọc từ biến môi trường hoặc file .env.

Model dùng cú pháp LiteLLM: "gemini/<tên model>", "ollama/<tên model>"...
API key do LiteLLM tự đọc từ biến môi trường theo nhà cung cấp (GEMINI_API_KEY, ...),
nên chỉ cần đặt trong .env; module này không bao giờ ghi key ra log.
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Any

from dotenv import find_dotenv, load_dotenv

# Biến môi trường
MODEL_ENV = "EXCEL2MD_MODEL"
BUDGET_ENV = "EXCEL2MD_TOKEN_BUDGET"
# Ngân sách token mặc định cho phần ngữ cảnh (Markdown) gửi AI
DEFAULT_TOKEN_BUDGET = 30_000


class AIError(Exception):
    """Lỗi hỏi đáp AI, thông báo tiếng Việt cho người dùng.

    kind: loại lỗi cho giao diện, hiện có "auth" (API key sai/thiếu/không có quyền); None = khác.
    """

    def __init__(self, message: str, kind: str | None = None) -> None:
        super().__init__(message)
        self.kind = kind


@dataclass(frozen=True)
class AIConfig:
    model: str
    token_budget: int = DEFAULT_TOKEN_BUDGET


def prepare_litellm_env() -> None:
    """Đặt biến môi trường trước khi import litellm.

    LITELLM_LOCAL_MODEL_COST_MAP: dùng bảng giá đi kèm thư viện, không tải qua mạng khi import.
    """
    os.environ.setdefault("LITELLM_LOCAL_MODEL_COST_MAP", "True")


def import_litellm() -> Any:
    """Import litellm (chậm, vài giây) khi thật sự cần; tắt thông báo debug nó tự in ra."""
    prepare_litellm_env()
    import litellm

    litellm.suppress_debug_info = True
    return litellm


def load_env() -> None:
    """Nạp file .env gần nhất (tìm từ thư mục hiện tại đi lên); không ghi đè biến đã có."""
    path = find_dotenv(usecwd=True)
    if path:
        load_dotenv(path, override=False)
    prepare_litellm_env()


def load_config(model: str | None = None, token_budget: int | None = None) -> AIConfig:
    """Đọc cấu hình; tham số truyền vào (từ dòng lệnh) được ưu tiên hơn biến môi trường."""
    load_env()
    model = (model or os.environ.get(MODEL_ENV, "")).strip()
    if not model:
        raise AIError(
            f"Chưa chọn model AI. Đặt biến {MODEL_ENV} trong file .env "
            "(ví dụ gemini/gemini-3.5-flash-lite hoặc ollama/qwen3) hoặc dùng --model."
        )
    if token_budget is None:
        raw = os.environ.get(BUDGET_ENV, "").strip()
        if raw:
            try:
                token_budget = int(raw)
            except ValueError:
                raise AIError(
                    f"{BUDGET_ENV} phải là số nguyên, đang là '{raw}'."
                ) from None
        else:
            token_budget = DEFAULT_TOKEN_BUDGET
    if token_budget < 1:
        raise AIError("Ngân sách token phải lớn hơn 0.")
    return AIConfig(model=model, token_budget=token_budget)
