"""Làm sạch và chuẩn hóa FlatTable thành CleanTable.

Các bước (theo thứ tự):
1. Cắt khoảng trắng: NBSP và khoảng trắng đặc biệt thành dấu cách, gom dấu cách liên tiếp,
   bỏ dòng trống/khoảng trắng quanh xuống dòng, chuẩn hóa NFC. Chuỗi rỗng và các dấu hiệu
   "không có dữ liệu" (NULL_MARKERS: "-", "N/A", "null"...) thành None. Giá trị lỗi Excel
   (ERROR_VALUES: "#DIV/0!", "#REF!", "#N/A"...) giữ nguyên chuỗi, không tính khi suy kiểu
   cột và được đếm vào ColumnInfo.errors.
2. Bỏ dòng trống hoàn toàn và cột trống hoàn toàn (cột không có dữ liệu VÀ không có tên
   tiêu đề thật, tức tên tự sinh "Cột_X"). Ô công thức thiếu cache KHÔNG bị coi là trống.
3. Chuẩn hóa số dạng chuỗi THEO CẢ CỘT (xem decide_number_style):
   - Mỗi chuỗi số được tách dấu âm ("-1.000" hoặc "(1.000)"), hậu tố "%", ký hiệu tiền
     ("đ", "₫", "VNĐ", "VND", "đồng", "$", "USD", "€", "EUR") ở đầu hoặc cuối, phần còn lại
     là "lõi" gồm chữ số, dấu chấm, dấu phẩy (và dấu cách nhóm 3 chữ số).
   - Mỗi lõi bỏ một phiếu cho kiểu VN (chấm hàng nghìn, phẩy thập phân) hoặc kiểu EN
     (phẩy hàng nghìn, chấm thập phân):
       * có cả chấm và phẩy: dấu xuất hiện SAU CÙNG là dấu thập phân;
       * chỉ có chấm: ≥2 dấu chấm -> VN; 1 dấu chấm mà phía sau KHÔNG đúng 3 chữ số -> EN;
       * chỉ có phẩy: ≥2 dấu phẩy -> EN; 1 dấu phẩy mà phía sau KHÔNG đúng 3 chữ số -> VN;
       * một dấu, sau đúng 3 chữ số ("1.500", "1,500") -> mơ hồ, không bỏ phiếu.
   - Cột theo kiểu có nhiều phiếu hơn; hòa hoặc không có phiếu -> VN (người dùng Việt Nam).
     Vì vậy "1.500" là 1500 nếu cột không có bằng chứng EN, nhưng là 1.5 nếu cột còn có
     "2.25" hoặc "1,000,000".
   - Lõi phải khớp đúng kiểu của cột (nhóm 3 chữ số sau dấu hàng nghìn), nếu không giữ
     nguyên chuỗi. Chuỗi bắt đầu bằng "0" theo sau là chữ số ("0912345678", "001") giữ
     nguyên chuỗi vì thường là mã/số điện thoại.
   - "%" -> chia 100 ("12%" -> 0.12); ký hiệu tiền -> số + ghi đơn vị vào ColumnInfo.currency.
4. Ngày: datetime/date -> "yyyy-mm-dd" (có giờ khác 0 thì "yyyy-mm-dd HH:MM[:SS]");
   chuỗi d/m/yyyy, d-m-yyyy, d.m.yyyy (năm 2 hoặc 4 chữ số) đọc NGÀY TRƯỚC, chỉ đổi thành
   tháng trước khi số đầu > 12; chuỗi ISO yyyy-mm-dd giữ nguyên.
5. Suy kiểu cột từ các ô không trống (không tính dòng tổng) và number_format (nếu có sheet):
   nhóm chiếm ≥ TYPE_MAJORITY là kiểu cột, không có nhóm nào đủ -> mixed. Nhóm số gồm
   integer/number/percent/currency; trong nhóm số: phần trăm chiếm đa số -> percent; có ký
   hiệu tiền (giá trị, number_format hoặc tên cột kiểu "(VNĐ)") -> currency; toàn số
   nguyên -> integer; còn lại number. Cột toàn ô trống/công thức thiếu cache thì suy từ
   number_format. Cột kiểu text giữ nguyên chuỗi gốc (đã cắt khoảng trắng).
   Cột có công thức ở ≥ FORMULA_MAJORITY số ô dữ liệu là cột tính toán: lưu công thức mẫu.
6. Dòng tổng: ô có dữ liệu đầu tiên của dòng (bỏ dấu, không phân biệt hoa thường) bắt đầu
   bằng TOTAL_PREFIXES, hoặc đúng bằng TOTAL_EXACT ("tổng", "cộng", có thể kèm ":" hay
   phần trong ngoặc); hoặc dòng có công thức SUM/SUBTOTAL cộng dọc ≥2 dòng nằm hoàn toàn
   phía trên (tổng cuối bảng) hoặc phía dưới (tổng đầu bảng) và chạm phần dữ liệu; nhận
   vùng "C2:C5", ô rời "C2,C3,C4", vùng cả cột "C:C" (xem is_total_formula); hoặc dòng cộng
   nhóm "Cộng/Tổng <tên>" mà các ô còn lại chỉ là số (is_group_total_row, cho .xls/CSV).
7. Thống kê (min, max, mean, sum) cho cột số, không tính dòng tổng.
"""

from __future__ import annotations

import datetime as dt
import math
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any, Literal

from excel2md.reader import Cell, Sheet

from .headers import UNNAMED_PREFIX
from .merges import MergeMap
from .models import CleanTable, ColumnInfo, ColumnKind, ColumnStats, FlatTable

# ---- Hằng số heuristic ----
# Tỉ lệ tối thiểu số ô cùng nhóm kiểu để quyết định kiểu cột
TYPE_MAJORITY = 0.8
# Tỉ lệ tối thiểu số ô có công thức để coi là cột tính toán
FORMULA_MAJORITY = 0.5
# Giá trị coi như ô trống (so sánh sau khi cắt khoảng trắng, viết thường)
NULL_MARKERS = frozenset(
    {"-", "--", "---", "—", "–", "n/a", "na", "null", "none", "...", "…"}
)
# Giá trị lỗi của Excel (so sánh viết hoa): giữ trong rows, không tính khi suy kiểu cột
ERROR_VALUES = frozenset(
    {
        "#DIV/0!",
        "#REF!",
        "#VALUE!",
        "#NAME?",
        "#NUM!",
        "#NULL!",
        "#N/A",
        "#SPILL!",
        "#CALC!",
        "#GETTING_DATA",
        "#FIELD!",
        "#BLOCKED!",
        "#CONNECT!",
        "#BUSY!",
        "#UNKNOWN!",
        "#ERR",  # mã lạ do xlrd trả về
    }
)
# Ký tự khoảng trắng đặc biệt đổi thành dấu cách
SPACE_CHARS = "\u00a0\u2007\u202f\u2002\u2003\u2009\t"
# Ký tự vô hình bị xóa
INVISIBLE_CHARS = "\u200b\u200c\u200d\ufeff"
# Ký hiệu tiền tệ (viết thường) -> mã ISO; thử ký hiệu dài trước
CURRENCY_SYMBOLS: dict[str, str] = {
    "vnđ": "VND",
    "vnd": "VND",
    "đồng": "VND",
    "₫": "VND",
    "đ": "VND",
    "usd": "USD",
    "$": "USD",
    "eur": "EUR",
    "€": "EUR",
}
# Từ khóa dòng tổng (đã bỏ dấu, viết thường)
TOTAL_PREFIXES = (
    "tong cong",
    "tong so",
    "grand total",
    "sub total",
    "subtotal",
    "total",
)
TOTAL_EXACT = ("tong", "cong")
# Dòng cộng nhóm "Cộng nhóm X", "Tổng phòng Y": ô đầu bắt đầu bằng các từ này, các ô còn lại
# chỉ là số/trống (khác dòng dữ liệu "Cộng tác viên" luôn có thêm ô chữ khác)
GROUP_TOTAL_WORDS = ("cong", "tong")
# Hàm tổng trong công thức
TOTAL_FUNCTIONS = ("SUM", "SUBTOTAL")

NumberStyle = Literal["vn", "en"]

_WS_RE = re.compile(r" {2,}")
_NUM_CORE_RE = re.compile(r"^\d[\d.,]*$")
_SPACE_GROUP_RE = re.compile(r"^\d{1,3}( \d{3})+([.,]\d+)?$")
_DATE_RE = re.compile(
    r"^(\d{1,2})([/.-])(\d{1,2})\2(\d{4}|\d{2})"
    r"(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$"
)
_ISO_DATE_RE = re.compile(
    r"^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$"
)
_CELL_REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])")
_RANGE_RE = re.compile(r"\$?[A-Z]{1,3}\$?(\d+)\s*:\s*\$?[A-Z]{1,3}\$?(\d+)")
_COLUMN_RANGE_RE = re.compile(
    r"(?<![A-Z$\d])\$?[A-Z]{1,3}\s*:\s*\$?[A-Z]{1,3}(?![A-Z\d(])"
)
_TOTAL_FUNC_RE = re.compile(
    r"\b(?:" + "|".join(TOTAL_FUNCTIONS) + r")\s*\(([^()]*)\)", re.IGNORECASE
)
_DATE_FORMAT_RE = re.compile(r"[dmyhs]", re.IGNORECASE)


# ============================== Chuỗi ==============================


def clean_text(value: str) -> str:
    """Cắt khoảng trắng thừa, NBSP, xuống dòng thừa; chuẩn hóa NFC."""
    s = unicodedata.normalize("NFC", value)
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    for ch in SPACE_CHARS:
        s = s.replace(ch, " ")
    for ch in INVISIBLE_CHARS:
        s = s.replace(ch, "")
    lines = [_WS_RE.sub(" ", line).strip() for line in s.split("\n")]
    return "\n".join(line for line in lines if line)


def is_null_marker(text: str) -> bool:
    return text.lower() in NULL_MARKERS


def is_error_value(value: Any) -> bool:
    """Giá trị lỗi của Excel: "#DIV/0!", "#REF!", "#N/A"..."""
    return isinstance(value, str) and value.strip().upper() in ERROR_VALUES


def strip_accents(text: str) -> str:
    """Bỏ dấu tiếng Việt, viết thường: "Tổng Cộng" -> "tong cong"."""
    s = unicodedata.normalize("NFD", text.lower()).replace("đ", "d")
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


# ============================== Số ==============================


@dataclass
class NumberToken:
    """Chuỗi số đã tách dấu, phần trăm, tiền tệ; core là phần chữ số còn lại."""

    core: str
    negative: bool = False
    percent: bool = False
    currency: str | None = None


def _strip_currency(s: str) -> tuple[str, str | None]:
    low = s.lower()
    for sym, code in CURRENCY_SYMBOLS.items():
        if low.endswith(sym):
            return s[: len(s) - len(sym)].strip(), code
        if low.startswith(sym):
            return s[len(sym) :].strip(), code
    return s, None


def tokenize_number(text: str) -> NumberToken | None:
    """Tách chuỗi kiểu số; None nếu không giống số (chưa quyết định dấu thập phân)."""
    s = text.strip()
    negative = False
    if len(s) > 2 and s[0] == "(" and s[-1] == ")":
        negative, s = True, s[1:-1].strip()
    s, currency = _strip_currency(s)
    percent = s.endswith("%")
    if percent:
        s = s[:-1].strip()
    if currency is None:
        s, currency = _strip_currency(s)
    if s[:1] in ("-", "−", "+"):
        negative = negative or s[0] != "+"
        s = s[1:].strip()
    if currency is None and not percent:
        s, currency = _strip_currency(s)
    if _SPACE_GROUP_RE.match(s):
        s = s.replace(" ", "")
    if not _NUM_CORE_RE.match(s) or s[-1] in ".,":
        return None
    # Số bắt đầu bằng 0 rồi đến chữ số: mã, số điện thoại -> giữ chuỗi
    if len(s) > 1 and s[0] == "0" and s[1].isdigit():
        return None
    return NumberToken(s, negative, percent, currency)


def _vote(core: str) -> NumberStyle | None:
    """Phiếu cho kiểu dấu của một lõi số (xem docstring module)."""
    dots, commas = core.count("."), core.count(",")
    if dots and commas:
        return "vn" if core.rfind(",") > core.rfind(".") else "en"
    if dots:
        if dots > 1:
            return "vn"
        return None if len(core) - core.rfind(".") - 1 == 3 else "en"
    if commas:
        if commas > 1:
            return "en"
        return None if len(core) - core.rfind(",") - 1 == 3 else "vn"
    return None


def decide_number_style(cores: list[str]) -> NumberStyle:
    """Chọn kiểu dấu cho CẢ CỘT theo đa số phiếu; hòa -> "vn"."""
    votes = Counter(v for v in map(_vote, cores) if v is not None)
    return "en" if votes["en"] > votes["vn"] else "vn"


def parse_core(core: str, style: NumberStyle) -> int | float | None:
    """Đổi lõi số theo kiểu dấu của cột; None nếu lõi không đúng kiểu."""
    thousands, decimal = (".", ",") if style == "vn" else (",", ".")
    if core.count(decimal) > 1:
        return None
    int_part, _, frac_part = core.partition(decimal)
    if thousands in int_part:
        groups = int_part.split(thousands)
        if not (1 <= len(groups[0]) <= 3 and all(len(g) == 3 for g in groups[1:])):
            return None
        int_part = "".join(groups)
    if not int_part.isdigit() or (frac_part and not frac_part.isdigit()):
        return None
    if not frac_part:
        return int(int_part)
    return float(f"{int_part}.{frac_part}")


def token_value(token: NumberToken, style: NumberStyle) -> int | float | None:
    num = parse_core(token.core, style)
    if num is None:
        return None
    if token.negative:
        num = -num
    if token.percent:
        try:
            num = float(Decimal(str(num)) / 100)
        except InvalidOperation:  # pragma: no cover - str(số) luôn hợp lệ
            return None
    return num


# ============================== Ngày ==============================


def format_datetime(value: dt.datetime | dt.date | dt.time) -> str:
    """Ngày -> "yyyy-mm-dd"; có giờ thì thêm " HH:MM" (và ":SS" nếu khác 0)."""
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0, 0):
            return value.date().isoformat()
        spec = "seconds" if value.second else "minutes"
        return value.isoformat(sep=" ", timespec=spec)
    if isinstance(value, dt.date):
        return value.isoformat()
    return value.isoformat(timespec="seconds" if value.second else "minutes")


def parse_date_text(text: str) -> str | None:
    """Chuỗi ngày kiểu VN (ngày trước) hoặc ISO -> chuỗi ISO; None nếu không phải ngày."""
    m = _ISO_DATE_RE.match(text)
    if m:
        year, month, day = int(m[1]), int(m[2]), int(m[3])
        time_parts = m.group(4, 5, 6)
    else:
        m = _DATE_RE.match(text)
        if not m:
            return None
        day, month = int(m[1]), int(m[3])
        year = int(m[4])
        if len(m[4]) == 2:
            year += 2000 if year < 70 else 1900
        if day <= 12 < month:  # chỉ đổi sang tháng trước khi bắt buộc
            day, month = month, day
        time_parts = m.group(5, 6, 7)
    try:
        if time_parts[0] is None:
            return dt.date(year, month, day).isoformat()
        h, mi, sec = (int(p) if p else 0 for p in time_parts)
        return format_datetime(dt.datetime(year, month, day, h, mi, sec))
    except ValueError:
        return None


# ============================== number_format ==============================


def _strip_format_literals(fmt: str) -> str:
    """Bỏ phần trong ngoặc kép, ký tự thoát và [màu] để xét mã định dạng."""
    s = re.sub(r'"[^"]*"', "", fmt)
    s = re.sub(r"\\.", "", s)
    return re.sub(r"\[[^\]$]*\]", "", s)


def format_currency(fmt: str | None) -> str | None:
    """Đơn vị tiền tệ trong number_format: "#,##0 ₫", '#,##0 "đ"', "[$$-409]#,##0"..."""
    if not fmt or fmt == "General":
        return None
    for m in re.finditer(r"\[\$([^\]-]*)-?[^\]]*\]", fmt):
        sym = m[1].strip().lower()
        if sym in CURRENCY_SYMBOLS:
            return CURRENCY_SYMBOLS[sym]
    # Chữ trong ngoặc kép: '#,##0 "đ"', '#,##0 "VNĐ"'
    literals = " ".join(re.findall(r'"([^"]*)"', fmt)).lower()
    for sym, code in CURRENCY_SYMBOLS.items():
        if sym in literals:
            return code
    # Ký hiệu trần (ngoài ngoặc kép và ngoặc vuông): "#,##0 ₫", "$#,##0.00", "#,##0 €"
    bare = re.sub(r"\[[^\]]*\]", "", re.sub(r'"[^"]*"', "", fmt))
    for sym in ("₫", "$", "€"):
        if sym in bare:
            return CURRENCY_SYMBOLS[sym]
    return None


def format_is_percent(fmt: str | None) -> bool:
    return bool(fmt) and "%" in _strip_format_literals(fmt)


def format_is_date(fmt: str | None) -> bool:
    if not fmt or fmt == "General":
        return False
    return bool(_DATE_FORMAT_RE.search(_strip_format_literals(fmt)))


def header_currency(name: str) -> str | None:
    """Đơn vị tiền trong tên cột, ví dụ "Số tiền (VNĐ)", "Đơn giá (đồng)"."""
    for part in re.findall(r"\(([^)]*)\)", name):
        code = CURRENCY_SYMBOLS.get(part.strip().lower())
        if code:
            return code
    return None


# ============================== Công thức ==============================


def formula_template(formula: str, row: int) -> str:
    """Thay số dòng tương đối bằng dòng hiện tại thành {r}: "=C5+D5" (dòng 5) -> "=C{r}+D{r}"."""

    def repl(m: re.Match[str]) -> str:
        if not m[3] and int(m[4]) == row:
            return f"{m[1]}{m[2]}{{r}}"
        return m[0]

    parts = re.split(r'("[^"]*")', formula)  # không đụng chuỗi trong ngoặc kép
    return "".join(p if p.startswith('"') else _CELL_REF_RE.sub(repl, p) for p in parts)


def _referenced_rows(args: str) -> list[tuple[int, int]] | None:
    """Các khoảng dòng (top, bottom) mà đối số của SUM/SUBTOTAL tham chiếu.

    Nhận vùng "C2:C5", ô rời "C2,C3" và kết hợp; vùng cả cột "C:C" trả None
    (phủ mọi dòng). Trả [] nếu không có tham chiếu nào.
    """
    if _COLUMN_RANGE_RE.search(args):
        return None
    spans: list[tuple[int, int]] = []
    for r1, r2 in _RANGE_RE.findall(args):
        top, bottom = sorted((int(r1), int(r2)))
        spans.append((top, bottom))
    for m in _CELL_REF_RE.finditer(_RANGE_RE.sub(" ", args)):
        spans.append((int(m[4]), int(m[4])))
    return spans


def is_total_formula(
    formula: str | None,
    row: int,
    first_data_row: int,
    last_data_row: int | None = None,
) -> bool:
    """Công thức SUM/SUBTOTAL cộng dọc các dòng dữ liệu khác của bảng.

    Đúng khi các dòng được tham chiếu (≥2 dòng khác nhau) nằm hoàn toàn phía TRÊN dòng `row`
    (dòng tổng cuối bảng) hoặc hoàn toàn phía DƯỚI (dòng tổng đầu bảng), và giao với phần
    dữ liệu [first_data_row, last_data_row]. Vùng cả cột ("C:C") được coi là cộng toàn bộ
    cột. Tham chiếu sang sheet khác ("Sheet2!C2:C5") bị bỏ qua.
    """
    if not formula:
        return False
    last = last_data_row if last_data_row is not None else math.inf
    for args in _TOTAL_FUNC_RE.findall(formula):
        if "!" in args:
            continue
        spans = _referenced_rows(args)
        if spans is None:
            return True
        if not spans:
            continue
        top = min(t for t, _ in spans)
        bottom = max(b for _, b in spans)
        if bottom == top:
            continue  # chỉ một dòng: cộng ngang, không phải dòng tổng
        above = bottom < row
        below = top > row
        touches_data = bottom >= first_data_row and top <= last
        if (above or below) and touches_data:
            return True
    return False


_NUMERIC_TEXT_RE = re.compile(r"^[-+(]?\s*\d[\d.,\s]*\)?\s*%?$")


def is_group_total_row(values: list[Any]) -> bool:
    """Dòng cộng nhóm: ô đầu "Cộng/Tổng <tên nhóm>", mọi ô khác là số hoặc trống, có >= 1 số.

    Bắt được dòng cộng nhóm của file không có công thức (.xls, CSV)."""
    filled = [
        v
        for v in values
        if v is not None and not (isinstance(v, str) and not v.strip())
    ]
    if len(filled) < 2 or not isinstance(filled[0], str):
        return False
    words = re.sub(r"\s+", " ", strip_accents(filled[0]).strip()).split(" ")
    if words[0] not in GROUP_TOTAL_WORDS or len(words) < 2:
        return False

    def numeric(v: Any) -> bool:
        if isinstance(v, bool):
            return False
        if isinstance(v, (int, float)):
            return True
        return isinstance(v, str) and bool(_NUMERIC_TEXT_RE.match(v.strip()))

    return all(numeric(v) for v in filled[1:])


def is_total_label(value: Any) -> bool:
    """Chữ trong ô đầu là nhãn dòng tổng ("Tổng cộng", "Cộng:", "TOTAL"...)."""
    if not isinstance(value, str):
        return False
    s = strip_accents(value).strip()
    s = re.sub(r"\s+", " ", s)
    for kw in TOTAL_PREFIXES:
        if s == kw or (s.startswith(kw) and not s[len(kw)].isalpha()):
            return True
    for kw in TOTAL_EXACT:
        rest = s[len(kw) :].strip() if s.startswith(kw) else None
        if rest is not None and (rest == "" or rest[0] in ":(-"):
            return True
    return False


# ============================== Làm sạch bảng ==============================

# Nhóm kiểu của một ô sau khi chuẩn hóa
_INT, _FLOAT, _PCT, _CUR, _DATE, _BOOL, _TEXT, _ERROR = (
    "int",
    "float",
    "percent",
    "currency",
    "date",
    "bool",
    "text",
    "error",
)
_NUMERIC_TAGS = {_INT, _FLOAT, _PCT, _CUR}


@dataclass
class _Slot:
    """Thông tin phụ của một ô trong quá trình làm sạch."""

    raw: Any  # giá trị sau clean_text (chuỗi) hoặc giá trị gốc
    cell: Cell | None  # ô gốc (ô trên-trái nếu thuộc vùng gộp) để lấy number_format
    formula: str | None  # công thức của chính ô (không lấy từ ô gộp)


def _first_pass(value: Any) -> Any:
    """Cắt khoảng trắng và đổi dấu hiệu trống thành None."""
    if isinstance(value, str):
        s = clean_text(value)
        return None if not s or is_null_marker(s) else s
    if isinstance(value, float) and math.isnan(value):
        return None
    return value


def _normalize(
    value: Any, style: NumberStyle, fmt: str | None
) -> tuple[Any, str | None, str | None]:
    """Chuẩn hóa một ô -> (giá trị, nhóm kiểu, đơn vị tiền)."""
    if value is None:
        return None, None, None
    if isinstance(value, bool):
        return value, _BOOL, None
    if isinstance(value, (dt.datetime, dt.date)):
        return format_datetime(value), _DATE, None
    if isinstance(value, dt.time):
        return format_datetime(value), _TEXT, None
    if isinstance(value, (int, float)):
        cur = format_currency(fmt)
        if cur:
            return value, _CUR, cur
        if format_is_percent(fmt):
            return value, _PCT, None
        if isinstance(value, float) and not value.is_integer():
            return value, _FLOAT, None
        return value, _INT, None
    if not isinstance(value, str):
        return str(value), _TEXT, None
    if is_error_value(value):
        return value, _ERROR, None
    low = value.lower()
    if low in ("true", "false"):
        return low == "true", _BOOL, None
    iso = parse_date_text(value)
    if iso is not None:
        return iso, _DATE, None
    token = tokenize_number(value)
    if token is not None:
        num = token_value(token, style)
        if num is not None:
            if token.currency:
                return num, _CUR, token.currency
            if token.percent:
                return num, _PCT, None
            return num, _INT if isinstance(num, int) else _FLOAT, None
    return value, _TEXT, None


def _kind_from_format(fmt: str | None) -> tuple[ColumnKind, str | None]:
    """Kiểu cột khi không có giá trị nào (ví dụ toàn công thức thiếu cache)."""
    if not fmt or fmt == "General":
        return ColumnKind.TEXT, None
    cur = format_currency(fmt)
    if cur:
        return ColumnKind.CURRENCY, cur
    if format_is_percent(fmt):
        return ColumnKind.PERCENT, None
    if format_is_date(fmt):
        return ColumnKind.DATE, None
    if re.search(r"[0#]\.[0#]", _strip_format_literals(fmt)):
        return ColumnKind.NUMBER, None
    return ColumnKind.INTEGER, None


def _infer_kind(
    tags: list[str], currencies: list[str], fmt: str | None, name: str
) -> tuple[ColumnKind, str | None]:
    """Suy kiểu cột từ nhóm kiểu của các ô không trống (không tính dòng tổng)."""
    if not tags:
        kind, cur = _kind_from_format(fmt)
        if kind in (ColumnKind.INTEGER, ColumnKind.NUMBER) and header_currency(name):
            return ColumnKind.CURRENCY, header_currency(name)
        return kind, cur
    counts = Counter(tags)
    n = len(tags)
    numeric = sum(counts[t] for t in _NUMERIC_TAGS)
    if numeric / n >= TYPE_MAJORITY:
        currency = Counter(currencies).most_common(1)[0][0] if currencies else None
        if counts[_PCT] * 2 > numeric:
            return ColumnKind.PERCENT, None
        currency = currency or header_currency(name)
        if currency:
            return ColumnKind.CURRENCY, currency
        if counts[_FLOAT] == 0:
            return ColumnKind.INTEGER, None
        return ColumnKind.NUMBER, None
    for tag, kind in ((_DATE, ColumnKind.DATE), (_BOOL, ColumnKind.BOOLEAN)):
        if counts[tag] / n >= TYPE_MAJORITY:
            return kind, None
    if counts[_TEXT] / n >= TYPE_MAJORITY:
        return ColumnKind.TEXT, None
    return ColumnKind.MIXED, None


def _stats(values: list[Any]) -> ColumnStats:
    nums = [
        v for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)
    ]
    missing = len(values) - len(nums)
    if not nums:
        return ColumnStats(count=0, missing=missing)
    total = sum(nums)
    return ColumnStats(
        count=len(nums),
        missing=missing,
        min=min(nums),
        max=max(nums),
        mean=total / len(nums),
        sum=total,
    )


def _slots(flat: FlatTable, sheet: Sheet | None) -> list[list[_Slot]]:
    merges = MergeMap(sheet.merged_ranges, flat.region) if sheet else None
    cols = flat.source_cols
    out: list[list[_Slot]] = []
    for r, row in zip(flat.source_rows, flat.rows, strict=True):
        line: list[_Slot] = []
        for c, value in zip(cols, row, strict=True):
            raw = _first_pass(value)
            if sheet is None or merges is None:
                line.append(_Slot(raw, None, None))
                continue
            own = sheet.get(r, c)
            line.append(
                _Slot(raw, merges.cell_at(sheet, r, c), own.formula if own else None)
            )
        out.append(line)
    return out


def _is_empty(slot: _Slot) -> bool:
    return slot.raw is None and slot.formula is None


def _detect_totals(
    flat: FlatTable, rows: list[list[_Slot]], src_rows: list[int]
) -> list[int]:
    first_data_row = flat.first_data_row
    last_data_row = flat.region.max_row
    totals: list[int] = []
    for i, (r, line) in enumerate(zip(src_rows, rows, strict=True)):
        first = next((s.raw for s in line if s.raw is not None), None)
        if (
            is_total_label(first)
            or is_group_total_row([s.raw for s in line])
            or any(
                is_total_formula(s.formula, r, first_data_row, last_data_row)
                for s in line
            )
        ):
            totals.append(i)
    return totals


def clean_table(flat: FlatTable, sheet: Sheet | None = None) -> CleanTable:
    """Làm sạch một FlatTable.

    sheet là sheet gốc của bảng, dùng để lấy number_format và công thức; không có sheet thì
    chỉ suy kiểu theo giá trị (không phát hiện dòng tổng bằng công thức, không có công thức mẫu).
    """
    slots = _slots(flat, sheet)
    src_rows = list(flat.source_rows)
    src_cols = flat.source_cols
    names = list(flat.columns)

    # Bỏ dòng trống hoàn toàn
    keep_rows = [i for i, line in enumerate(slots) if not all(map(_is_empty, line))]
    slots = [slots[i] for i in keep_rows]
    src_rows = [src_rows[i] for i in keep_rows]
    # Bỏ cột không có dữ liệu và không có tên thật
    keep_cols = [
        j
        for j, name in enumerate(names)
        if not name.startswith(UNNAMED_PREFIX)
        or any(not _is_empty(line[j]) for line in slots)
    ]
    slots = [[line[j] for j in keep_cols] for line in slots]
    src_cols = [src_cols[j] for j in keep_cols]
    names = [names[j] for j in keep_cols]

    totals = _detect_totals(flat, slots, src_rows)
    total_set = set(totals)
    n_rows = len(slots)
    out_rows: list[list[Any]] = [[None] * len(names) for _ in range(n_rows)]
    columns: list[ColumnInfo] = []

    for j, name in enumerate(names):
        col = [line[j] for line in slots]
        fmts = Counter(
            s.cell.number_format
            for s in col
            if s.cell is not None and s.cell.number_format != "General"
        )
        fmt = fmts.most_common(1)[0][0] if fmts else None
        # Kiểu dấu số: xét mọi chuỗi kiểu số trong cột
        cores = [
            t.core
            for s in col
            if isinstance(s.raw, str) and (t := tokenize_number(s.raw)) is not None
        ]
        style = decide_number_style(cores)

        tags: list[str] = []
        currencies: list[str] = []
        empty = errors = uncached = 0
        for i, s in enumerate(col):
            cell_fmt = s.cell.number_format if s.cell is not None else None
            value, tag, cur = _normalize(s.raw, style, cell_fmt)
            out_rows[i][j] = value
            if i in total_set:
                continue
            if tag is None:
                empty += 1
                if s.raw is None and s.formula is not None:
                    uncached += 1
                continue
            if tag == _ERROR:
                errors += 1  # không tính khi suy kiểu cột
                continue
            tags.append(tag)
            if cur:
                currencies.append(cur)
        kind, currency = _infer_kind(tags, currencies, fmt, name)

        if kind is ColumnKind.TEXT:
            # Cột chữ: giữ chuỗi gốc đã cắt khoảng trắng (mã số, số điện thoại...)
            for i, s in enumerate(col):
                if isinstance(s.raw, str):
                    out_rows[i][j] = s.raw
        elif kind is ColumnKind.INTEGER:
            for row in out_rows:
                v = row[j]
                if isinstance(v, float) and v.is_integer():
                    row[j] = int(v)

        data_idx = [i for i in range(n_rows) if i not in total_set]
        formulas = [(src_rows[i], col[i].formula) for i in data_idx if col[i].formula]
        template = None
        if data_idx and len(formulas) / len(data_idx) >= FORMULA_MAJORITY:
            template = formula_template(formulas[0][1], formulas[0][0])

        stats = None
        if kind.is_numeric:
            stats = _stats([out_rows[i][j] for i in data_idx])
        columns.append(
            ColumnInfo(
                name=name,
                kind=kind,
                source_col=src_cols[j],
                currency=currency,
                number_format=fmt,
                formula=template,
                empty=empty,
                uncached=uncached,
                errors=errors,
                stats=stats,
            )
        )

    return CleanTable(
        flat=flat,
        columns=columns,
        rows=out_rows,
        source_rows=src_rows,
        total_indices=totals,
    )


def clean_tables(
    tables: list[FlatTable], sheet: Sheet | None = None
) -> list[CleanTable]:
    """Làm sạch nhiều bảng của cùng một sheet."""
    return [clean_table(t, sheet) for t in tables]
