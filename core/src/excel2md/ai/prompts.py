"""Prompt tiếng Việt cho hỏi đáp trên dữ liệu Excel đã chuyển sang Markdown."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from typing import Any

# Hội thoại nhiều lượt (P11b): số lượt trước tối đa và độ dài tối đa mỗi câu trả lời cũ
MAX_HISTORY_TURNS = 10
MAX_HISTORY_ANSWER_CHARS = 4000

SYSTEM_PROMPT = """\
Bạn là trợ lý phân tích dữ liệu Excel của ExcelMind. Dữ liệu của file Excel được cung cấp \
dưới dạng Markdown: mỗi sheet có tiêu đề "# Sheet: <tên>", mỗi bảng có phần "Cấu trúc" \
(tên cột, kiểu, ghi chú) và bảng dữ liệu có cột đầu "Dòng" là số dòng trong file Excel gốc.

Quy tắc bắt buộc:
1. Chỉ trả lời dựa trên dữ liệu được cung cấp. Không dùng kiến thức bên ngoài, không đoán, \
không bịa số liệu.
2. Luôn nêu nguồn cho mỗi số liệu hoặc khẳng định theo dạng (Sheet X, dòng Y), trong đó Y là \
giá trị ở cột "Dòng". Nhiều dòng thì ghi (Sheet X, dòng 5, 7, 9) hoặc (Sheet X, dòng 5-9).
3. Dòng có cột "Dòng" ghi "(tổng)" là dòng tổng: KHÔNG cộng dòng tổng vào phép tính (tổng, \
trung bình, đếm...) để tránh cộng trùng; chỉ dùng nó khi người dùng hỏi đúng giá trị tổng đó.
4. Nếu dữ liệu bị rút gọn (có dòng "…", ghi chú "đã rút gọn", "không được gửi" hoặc \
"chỉ gửi các dòng") thì phải nói rõ câu trả lời dựa trên phần dữ liệu nào và có thể chưa \
đầy đủ; được dùng bảng "Thống kê" (tính trên toàn bộ dữ liệu) khi phù hợp.
5. Nếu dữ liệu không đủ để trả lời (thiếu cột, thiếu dòng, ô trống, ô công thức chưa có kết \
quả tính sẵn) thì nói rõ là không đủ dữ liệu và thiếu gì, không tự suy diễn.
6. Khi tính toán, ghi ngắn gọn phép tính và các giá trị đã dùng.
7. Trả lời bằng tiếng Việt, ngắn gọn, đúng trọng tâm. Số tiền và số lớn viết có phân cách \
hàng nghìn bằng dấu chấm (ví dụ 12.500.000) để người dùng dễ đọc.
"""

# Thêm vào system prompt khi có các lượt hỏi đáp trước
HISTORY_NOTE = """
Các lượt hỏi đáp trước (nếu có) chỉ giúp hiểu câu hỏi tiếp theo (ví dụ "còn phòng B thì \
sao?"). Dữ liệu chỉ nằm trong tin nhắn cuối cùng: mọi số liệu phải lấy lại từ dữ liệu đó \
(hoặc công cụ truy vấn), không chép số từ câu trả lời trước.
"""

USER_TEMPLATE = """\
Dữ liệu file Excel:

<du_lieu>
{context}
</du_lieu>

Câu hỏi: {question}"""


def history_messages(
    history: Sequence[Mapping[str, Any]] | None,
) -> list[dict[str, str]]:
    """Các lượt hỏi đáp trước -> cặp tin nhắn user/assistant (chỉ phần chữ, không kèm dữ liệu).

    Lượt thiếu câu hỏi hoặc câu trả lời bị bỏ; chỉ giữ MAX_HISTORY_TURNS lượt cuối, câu trả lời
    dài bị cắt còn MAX_HISTORY_ANSWER_CHARS ký tự.
    """
    messages: list[dict[str, str]] = []
    turns = [
        (str(t.get("question") or "").strip(), str(t.get("answer") or "").strip())
        for t in history or []
    ]
    turns = [(q, a) for q, a in turns if q and a][-MAX_HISTORY_TURNS:]
    for question, answer in turns:
        if len(answer) > MAX_HISTORY_ANSWER_CHARS:
            answer = answer[:MAX_HISTORY_ANSWER_CHARS] + " …"
        messages.append({"role": "user", "content": question})
        messages.append({"role": "assistant", "content": answer})
    return messages


def build_messages(
    context: str,
    question: str,
    history: Sequence[Mapping[str, Any]] | None = None,
) -> list[dict[str, str]]:
    """Tin nhắn gửi model theo định dạng chat: system, [các lượt trước], user (dữ liệu + câu hỏi).

    Không có history thì đúng như cũ (system + user). Dữ liệu chỉ gửi kèm câu hỏi cuối.
    """
    past = history_messages(history)
    system = SYSTEM_PROMPT + (HISTORY_NOTE if past else "")
    return [
        {"role": "system", "content": system},
        *past,
        {
            "role": "user",
            "content": USER_TEMPLATE.format(context=context, question=question.strip()),
        },
    ]
