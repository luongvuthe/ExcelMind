"""Tiện ích chung: tên người Việt, định dạng số/ngày kiểu Việt Nam, mã hóa cp1258."""

from __future__ import annotations

import math
import unicodedata
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal

import numpy as np

SURNAMES = [
    "Nguyễn", "Trần", "Lê", "Phạm", "Hoàng", "Huỳnh", "Phan", "Vũ", "Võ", "Đặng",
    "Bùi", "Đỗ", "Hồ", "Ngô", "Dương", "Lý",
]  # fmt: skip
SURNAME_WEIGHTS = np.array(
    [38, 11, 9.5, 7, 5, 4, 4.5, 3.9, 3, 2.1, 2, 1.4, 1.3, 1.3, 1, 0.5]
)
SURNAME_WEIGHTS = SURNAME_WEIGHTS / SURNAME_WEIGHTS.sum()
MIDDLE = [
    "Văn", "Thị", "Đức", "Minh", "Hữu", "Ngọc", "Thanh", "Quang", "Thu", "Hoài",
    "Gia", "Bảo", "Xuân", "Kim", "Anh", "Thùy", "Phương", "Mạnh", "Công", "Tuấn",
]  # fmt: skip
GIVEN = [
    "An", "Anh", "Bình", "Châu", "Chi", "Cường", "Dũng", "Duy", "Giang", "Hà",
    "Hải", "Hạnh", "Hiếu", "Hoa", "Hòa", "Hùng", "Huy", "Hương", "Khánh", "Khoa",
    "Lan", "Linh", "Long", "Mai", "Minh", "My", "Nam", "Nga", "Ngân", "Nhung",
    "Phong", "Phúc", "Phương", "Quân", "Quyên", "Quỳnh", "Sơn", "Tâm", "Thảo", "Thắng",
    "Thành", "Trang", "Trung", "Tú", "Tuấn", "Vân", "Việt", "Vinh", "Yến", "Hiền",
    "Đạt", "Định", "Hậu", "Kiên", "Lâm", "Lộc", "Nhi", "Oanh", "Tài", "Thư",
]  # fmt: skip


def unique_names(rng: np.random.Generator, n: int) -> list[str]:
    """n họ tên Việt Nam không trùng nhau."""
    seen: set[str] = set()
    out: list[str] = []
    while len(out) < n:
        name = (
            f"{rng.choice(SURNAMES, p=SURNAME_WEIGHTS)} "
            f"{rng.choice(MIDDLE)} {rng.choice(GIVEN)}"
        )
        if name not in seen:
            seen.add(name)
            out.append(name)
    return out


def split_sizes(
    rng: np.random.Generator, n: int, k: int, min_size: int = 3
) -> list[int]:
    """Chia n dòng thành k nhóm, mỗi nhóm ít nhất min_size dòng."""
    min_size = min(min_size, n // k)
    rest = n - min_size * k
    weights = rng.dirichlet(np.full(k, 4.0))
    extra = np.floor(weights * rest).astype(int)
    extra[: rest - extra.sum()] += 1
    return [int(min_size + e) for e in extra]


def round_half_up(x: float, ndigits: int) -> float:
    """Làm tròn nửa lên (giống hàm ROUND của Excel), tránh lỗi làm tròn kiểu ngân hàng."""
    q = Decimal(1).scaleb(-ndigits)
    return float(Decimal(repr(float(x))).quantize(q, rounding=ROUND_HALF_UP))


def to_py(v):
    """Đổi kiểu numpy sang kiểu Python thường (để ghi YAML/JSON)."""
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    if isinstance(v, np.bool_):
        return bool(v)
    return v


def fmt_vn_number(x: float, decimals: int | None = None) -> str:
    """Số kiểu Việt Nam: 1.234.567 hoặc 7,25 (decimals=None: tự bỏ số 0 thừa)."""
    x = float(x)
    if decimals is None:
        if x.is_integer():
            decimals = 0
        else:
            decimals = len(f"{x:.6f}".rstrip("0").split(".")[1])
    x = round_half_up(x, decimals)
    neg = x < 0
    s = f"{abs(x):.{decimals}f}"
    int_part, _, frac = s.partition(".")
    groups = []
    while len(int_part) > 3:
        groups.insert(0, int_part[-3:])
        int_part = int_part[:-3]
    groups.insert(0, int_part)
    out = ".".join(groups) + ("," + frac if frac else "")
    return ("-" if neg else "") + out


def fmt_vn_date(d: date | datetime) -> str:
    return d.strftime("%d/%m/%Y")


def nice_between(lo: float, hi: float) -> float | None:
    """Số 'tròn' nhất t thỏa lo < t < hi (dùng làm ngưỡng trong câu hỏi)."""
    if hi <= lo:
        return None
    top = math.floor(math.log10(max(abs(hi), 1e-9))) + 1
    for e in range(top, -4, -1):
        for m in (5, 2, 1):
            step = m * 10.0**e
            t = round((math.floor(lo / step) + 1) * step, 6)
            if lo < t < hi:
                return int(t) if float(t).is_integer() else t
    return None


def cap(s: str) -> str:
    """Viết hoa chữ cái đầu câu."""
    return s[:1].upper() + s[1:] if s else s


def encode_cp1258(text: str) -> bytes:
    """Mã hóa cp1258 (Windows-1258): chữ có dấu thanh lưu dạng chữ gốc + dấu tổ hợp."""
    out = bytearray()
    for ch in unicodedata.normalize("NFC", text):
        try:
            out += ch.encode("cp1258")
            continue
        except UnicodeEncodeError:
            pass
        d = unicodedata.normalize("NFD", ch)
        base, marks = d[0], d[1:]
        # ghép chữ gốc với một dấu (ô, ơ, ư, â, ê, ă) rồi thêm dấu thanh tổ hợp; "ộ" có
        # NFD là o + dấu nặng + dấu mũ nên phải thử từng dấu, không chỉ tiền tố.
        options = [(base + m, marks[:k] + marks[k + 1 :]) for k, m in enumerate(marks)]
        options.append((base, marks))
        for head, rest in options:
            try:
                enc = unicodedata.normalize("NFC", head).encode("cp1258") + rest.encode(
                    "cp1258"
                )
            except UnicodeEncodeError:
                continue
            out += enc
            break
        else:
            raise UnicodeEncodeError("cp1258", ch, 0, 1, "không mã hóa được")
    return bytes(out)


def decode_cp1258(data: bytes) -> str:
    return unicodedata.normalize("NFC", data.decode("cp1258"))
