"""Chạy đánh giá ExcelMind (P7b): so 3 cách biến file thành văn bản trên cùng bộ câu hỏi.

Chạy (trong core/):
    uv run --group eval python ../eval/run_eval.py --split dev [--modes ours,markitdown]
        [--model gemini/gemini-3.8-flash] [--limit N] [--ids a,b] [--rpm 10] [--workers 1]
        [--offline]

Chế độ (mode):
    raw_csv     pandas đọc từng sheet (header=None) rồi to_csv; file CSV gửi nguyên văn bản.
    markitdown  thư viện markitdown[xlsx,xls] (chuyển máy móc).
    ours        pipeline ExcelMind: convert + build_context (ngân sách token như sản phẩm).
    ours_tools  ngữ cảnh như ours + công cụ query_table (vòng lặp excel2md.ai.tools).
    ours_tools_lite  PHƯƠNG PHÁP CHÍNH (từ P7d): ngữ cảnh gọn build_tool_context (Cấu trúc +
                dòng mẫu + giá trị phân loại) + query_table — đúng như ask(tools=True).
    raw_csv_tools  ĐỐI CHỨNG: ngữ cảnh như raw_csv + cùng công cụ truy vấn nhưng chạy trên bảng
                pandas đọc thô (naive_tools.py), không qua P2–P4.
Mọi chế độ dùng CHUNG system prompt và mẫu câu hỏi, temperature 0; chỉ khác phần dữ liệu
(chế độ có công cụ thêm hướng dẫn dùng công cụ).

Chấm điểm: number/percent so theo tolerance; date so ISO; text/list chuẩn hóa (bỏ dấu, chữ
thường) rồi so khớp, không khớp thì nhờ LLM chấm (lưu lý do).
Mọi phản hồi (trả lời và chấm) được cache ở eval/cache/ nên chạy lại không tốn tiền.
Kết quả ghi (gộp theo id + mode) vào eval/results/<ngày>_<model>.csv.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import logging
import os
import re
import sys
import threading
import time
import unicodedata
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

import yaml

EVAL_DIR = Path(__file__).resolve().parent
DATASET_DIR = EVAL_DIR / "dataset"
FILES_DIR = DATASET_DIR / "files"
QUESTIONS_PATH = DATASET_DIR / "questions.yaml"
CACHE_DIR = EVAL_DIR / "cache"
RESULTS_DIR = EVAL_DIR / "results"

MODES = [
    "raw_csv", "markitdown", "ours", "ours_tools", "ours_tools_lite", "raw_csv_tools",
]  # fmt: skip
# Các chế độ AI được gọi công cụ query_table
TOOL_MODES = {"ours_tools", "ours_tools_lite", "raw_csv_tools"}
DEFAULT_MODEL = "gemini/gemini-3.8-flash"
TEMPERATURE = 0.0
# Ngân sách token cho chế độ ours (bằng mặc định của sản phẩm)
OURS_TOKEN_BUDGET = 30_000
# Đổi khi sửa prompt/cách chấm để cache cũ không bị dùng nhầm
PROMPT_VERSION = "p7b-v1"
# Đổi khi sửa bộ truy vấn / prompt công cụ (chế độ ours_tools)
TOOLS_VERSION = "tools-v1"
JUDGE_VERSION = "judge-v1"
# Giới hạn tốc độ và thử lại
DEFAULT_RPM = 10
MAX_RETRIES = 8
# Bằng excel2md.ai.tools.MAX_TOOL_ROUNDS (không import để run_eval không tải lõi khi khởi động)
MAX_TOOL_ROUNDS = 5
BACKOFF_BASE = 5.0  # giây, nhân đôi mỗi lần
BACKOFF_MAX = 120.0
RETRYABLE_ERRORS = {
    "RateLimitError",
    "ServiceUnavailableError",
    "InternalServerError",
    "Timeout",
    "APIConnectionError",
}

logger = logging.getLogger("run_eval")

# ---------------------------------------------------------------------------
# Prompt chung cho mọi chế độ

SYSTEM_PROMPT = """\
Bạn là trợ lý phân tích dữ liệu bảng tính. Nội dung một file Excel hoặc CSV được cung cấp \
trong thẻ <du_lieu>. Hãy trả lời câu hỏi của người dùng.

Quy tắc:
1. Chỉ dựa vào dữ liệu được cung cấp, không đoán, không dùng kiến thức bên ngoài.
2. Dòng cộng/tổng (ví dụ "Tổng cộng", "Cộng") không phải là một bản ghi: không tính nó vào \
tổng, trung bình, đếm, lớn nhất/nhỏ nhất.
3. Có thể giải thích ngắn gọn cách tính. Dòng CUỐI CÙNG của câu trả lời phải có đúng dạng:
ĐÁP ÁN: <giá trị>
   - Số: chỉ ghi số, không ghi đơn vị, không phân cách hàng nghìn, dùng dấu chấm thập phân \
(ví dụ 1234567.5). Tỉ lệ phần trăm ghi kèm dấu % (ví dụ 85.3%).
   - Ngày: dạng yyyy-mm-dd.
   - Tên: ghi đầy đủ đúng như trong dữ liệu.
   - Nhiều mục: ngăn cách bằng dấu chấm phẩy (ví dụ: A; B; C).
   - Không đủ dữ liệu để trả lời: ĐÁP ÁN: KHÔNG ĐỦ DỮ LIỆU
"""

USER_TEMPLATE = """\
<du_lieu>
{context}
</du_lieu>

Câu hỏi: {question}"""

JUDGE_PROMPT = """\
Bạn là người chấm bài khách quan. So sánh câu trả lời của một hệ thống hỏi đáp dữ liệu với \
đáp án chuẩn.

Câu hỏi: {question}
Đáp án chuẩn: {gold}
Đáp án cuối của hệ thống: {extracted}
Toàn bộ câu trả lời của hệ thống:
<tra_loi>
{response}
</tra_loi>

Tiêu chí: ĐÚNG khi đáp án cuối chỉ cùng một thực thể/giá trị (hoặc cùng tập hợp, không xét \
thứ tự) với đáp án chuẩn. Chấp nhận khác biệt viết hoa, dấu câu, viết tắt hiển nhiên, thiếu \
hoặc thừa tiền tố chung (ví dụ "Chi nhánh", "Phường"). SAI khi thiếu hoặc thừa mục, nêu \
thực thể khác, nêu nhiều phương án, hoặc trả lời không đủ dữ liệu.
Chỉ trả về JSON một dòng: {{"correct": true hoặc false, "reason": "<lý do ngắn, tiếng Việt>"}}"""


def build_messages(
    context: str, question: str, tools: bool = False, raw_tools: bool = False
) -> list[dict[str, str]]:
    system = SYSTEM_PROMPT
    if raw_tools:  # chế độ đối chứng raw_csv_tools: hướng dẫn công cụ trên bảng pandas
        from naive_tools import RAW_TOOLS_PROMPT

        system += "\n" + RAW_TOOLS_PROMPT
    elif tools:  # chế độ ours_tools*: thêm hướng dẫn dùng công cụ query_table
        from excel2md.ai import TOOLS_PROMPT

        system += "\n" + TOOLS_PROMPT
    return [
        {"role": "system", "content": system},
        {
            "role": "user",
            "content": USER_TEMPLATE.format(context=context, question=question.strip()),
        },
    ]


# ---------------------------------------------------------------------------
# Câu hỏi


@dataclass
class Question:
    id: str
    file: str
    sheet: Any
    question: str
    answer: Any
    answer_type: str
    tolerance: float | None
    category: str
    layout: list[str]
    split: str
    source: str
    verified: bool = True


def load_questions(path: Path = QUESTIONS_PATH) -> list[Question]:
    raw = yaml.safe_load(path.read_text(encoding="utf-8")) or []
    out = []
    for q in raw:
        if q.get("answer") is None:  # câu real chưa có đáp án
            continue
        ans = q["answer"]
        if isinstance(ans, date):
            ans = ans.isoformat()
        out.append(
            Question(
                id=q["id"],
                file=q["file"],
                sheet=q.get("sheet"),
                question=q["question"],
                answer=ans,
                answer_type=q["answer_type"],
                tolerance=q.get("tolerance"),
                category=q["category"],
                layout=list(q.get("layout") or []),
                split=q["split"],
                source=q.get("source", "synthetic"),
                verified=bool(q.get("verified", True)),
            )
        )
    return out


# ---------------------------------------------------------------------------
# Ba chế độ biến file thành văn bản


@dataclass
class ModeContext:
    text: str
    truncated: bool = False
    # Document của pipeline (chế độ ours/ours_tools) để chạy công cụ truy vấn
    document: Any = None


def _decode_text(data: bytes) -> str:
    """Giải mã file CSV: UTF-8 (có/không BOM), không được thì cp1258."""
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return unicodedata.normalize("NFC", data.decode("cp1258", errors="replace"))


def raw_csv_text(path: Path) -> str:
    """Mỗi sheet: dòng '## Sheet: <tên>' rồi CSV của pandas (header=None, không index)."""
    import pandas as pd

    if path.suffix.lower() == ".csv":
        return _decode_text(path.read_bytes())
    sheets = pd.read_excel(path, sheet_name=None, header=None)
    parts = []
    for name, df in sheets.items():
        parts.append(f"## Sheet: {name}\n{df.to_csv(index=False, header=False)}")
    return "\n".join(parts)


_markitdown_lock = threading.Lock()
_markitdown: Any = None


def markitdown_text(path: Path) -> str:
    global _markitdown
    with _markitdown_lock:
        if _markitdown is None:
            from markitdown import MarkItDown

            _markitdown = MarkItDown()
        return _markitdown.convert(str(path)).text_content


class ContextBuilder:
    """Dựng phần dữ liệu cho từng chế độ; cache kết quả chuyển đổi theo file."""

    def __init__(self, model: str, count_tokens: Callable[[str], int] | None = None):
        self.model = model
        self._count = count_tokens
        self._lock = threading.Lock()
        self._text: dict[tuple[str, str], str] = {}
        self._docs: dict[str, Any] = {}

    def _counter(self) -> Callable[[str], int]:
        if self._count is None:
            from excel2md.ai import make_token_counter

            self._count = make_token_counter(self.model)
        return self._count

    def build(self, mode: str, q: Question) -> ModeContext:
        path = FILES_DIR / q.file
        if mode in ("ours", "ours_tools", "ours_tools_lite"):
            return self._ours(path, q.question, lite=mode == "ours_tools_lite")
        text_mode = "raw_csv" if mode == "raw_csv_tools" else mode
        key = (text_mode, q.file)
        with self._lock:
            if key not in self._text:
                if text_mode == "raw_csv":
                    self._text[key] = raw_csv_text(path)
                elif text_mode == "markitdown":
                    self._text[key] = markitdown_text(path)
                else:
                    raise ValueError(f"Chế độ không hợp lệ: {mode}")
            if mode != "raw_csv_tools":
                return ModeContext(self._text[key])
            book = self._docs.get(("naive", str(path)))
            if book is None:
                from naive_tools import NaiveWorkbook

                book = self._docs[("naive", str(path))] = NaiveWorkbook(path)
            return ModeContext(self._text[key], document=book)

    def _ours(self, path: Path, question: str, lite: bool = False) -> ModeContext:
        from excel2md.ai import build_context, build_tool_context
        from excel2md.pipeline import convert

        with self._lock:
            doc = self._docs.get(str(path))
            if doc is None:
                doc = self._docs[str(path)] = convert(path)
            if lite:
                ctx = build_tool_context(doc, question, self._counter())
            else:
                ctx = build_context(
                    doc, question, self._counter(), token_budget=OURS_TOKEN_BUDGET
                )
        return ModeContext(ctx.text, ctx.truncated, doc)


# ---------------------------------------------------------------------------
# Gọi model: giới hạn tốc độ, thử lại, cache


class QuotaExhausted(Exception):
    """Hết hạn mức theo ngày: dừng cả lượt chạy (đã cache phần đã xong)."""


class RateLimiter:
    """Giãn cách các lần gọi để không quá rpm lần/phút (dùng chung giữa các luồng)."""

    def __init__(self, rpm: float, clock: Callable[[], float] = time.monotonic,
                 sleep: Callable[[float], None] = time.sleep):  # fmt: skip
        self.interval = 60.0 / rpm if rpm > 0 else 0.0
        self._next = 0.0
        self._lock = threading.Lock()
        self._clock = clock
        self._sleep = sleep

    def wait(self) -> None:
        with self._lock:
            now = self._clock()
            start = max(now, self._next)
            self._next = start + self.interval
        if start > now:
            self._sleep(start - now)


def _error_name(exc: BaseException) -> str | None:
    for cls in type(exc).__mro__:
        if cls.__name__ in RETRYABLE_ERRORS:
            return cls.__name__
    return None


def retry_after_seconds(exc: BaseException) -> float | None:
    """Đọc thời gian chờ gợi ý từ lỗi (retryDelay của Gemini, 'retry in 12.5s', header)."""
    msg = str(exc)
    m = re.search(r'"retryDelay"\s*:\s*"(\d+(?:\.\d+)?)s"', msg) or re.search(
        r"retry in (\d+(?:\.\d+)?)\s*s", msg, re.IGNORECASE
    )
    if m:
        return float(m.group(1))
    headers = getattr(getattr(exc, "response", None), "headers", None) or {}
    try:
        value = headers.get("retry-after")
        return float(value) if value is not None else None
    except (TypeError, ValueError):
        return None


def is_daily_quota(exc: BaseException) -> bool:
    msg = str(exc)
    return _error_name(exc) == "RateLimitError" and bool(
        re.search(r"PerDay|per day|daily", msg, re.IGNORECASE)
    )


@dataclass
class Completion:
    text: str
    tokens_in: int
    tokens_out: int
    latency: float
    cached: bool = False
    # Số lần gọi công cụ query_table (chế độ ours_tools)
    tool_calls: int = 0


CompletionFn = Callable[[str, list[dict[str, str]]], Completion]


def litellm_completion(model: str, messages: list[dict[str, str]]) -> Completion:
    from excel2md.ai.config import import_litellm

    litellm = import_litellm()
    started = time.perf_counter()
    resp = litellm.completion(
        model=model,
        messages=messages,
        temperature=TEMPERATURE,
        # LiteLLM chặn temperature với một số model mới (Gemini 3.x) dù API vẫn nhận
        allowed_openai_params=["temperature"],
    )
    latency = time.perf_counter() - started
    text = resp.choices[0].message.content or ""
    usage = getattr(resp, "usage", None)
    return Completion(
        text=text,
        tokens_in=int(getattr(usage, "prompt_tokens", 0) or 0),
        tokens_out=int(getattr(usage, "completion_tokens", 0) or 0),
        latency=latency,
    )


class Client:
    """Gọi model qua cache + giới hạn tốc độ + thử lại với lỗi 429/5xx."""

    def __init__(
        self,
        model: str,
        completion: CompletionFn | None = None,
        rpm: float = DEFAULT_RPM,
        raw: Callable[..., Any] | None = None,
        cache_dir: Path = CACHE_DIR,
        offline: bool = False,
        sleep: Callable[[float], None] = time.sleep,
    ) -> None:
        self.model = model
        self._completion = completion or litellm_completion
        # Gọi model "thô" (có tools) cho vòng lặp công cụ; mặc định litellm.completion
        self._raw = raw
        self._limiter = RateLimiter(rpm, sleep=sleep)
        self._sleep = sleep
        self.cache_dir = cache_dir
        self.offline = offline
        self.calls = 0

    def _cache_path(self, key: str) -> Path:
        return self.cache_dir / key[:2] / f"{key}.json"

    def call_raw(self, **kwargs: Any) -> Any:
        """Một lần gọi model (giới hạn tốc độ + thử lại), trả phản hồi gốc; không cache."""
        if self._raw is None:
            from excel2md.ai.config import import_litellm

            self._raw = import_litellm().completion
        raw = self._raw
        return self._retry(lambda: raw(model=self.model, **kwargs))

    def complete(
        self,
        key: str,
        messages: list[dict[str, str]],
        producer: Callable[[], Completion] | None = None,
    ) -> Completion:
        """Câu trả lời cho messages, có cache theo key. producer (nếu có) tự gọi model qua
        call_raw (vòng lặp công cụ: nhiều lượt gọi, mỗi lượt đã có giới hạn tốc độ/thử lại)."""
        path = self._cache_path(key)
        data = json.loads(path.read_text(encoding="utf-8")) if path.exists() else None
        # Phản hồi rỗng là bất thường (lỗi phía model): không dùng lại, gọi lại. Ngoại lệ: rỗng
        # sau khi đã dùng hết MAX_TOOL_ROUNDS lượt công cụ là thất bại thật của phương pháp
        # (truy vấn lỗi liên tục), giữ làm kết quả cuối để không cho thêm lượt làm lại.
        if data is not None and (
            str(data.get("text", "")).strip()
            or data.get("tool_calls", 0) >= MAX_TOOL_ROUNDS
        ):
            return Completion(
                data["text"],
                data["tokens_in"],
                data["tokens_out"],
                data["latency"],
                cached=True,
                tool_calls=data.get("tool_calls", 0),
            )
        if self.offline:
            raise LookupError("chưa có trong cache (--offline)")
        result = producer() if producer else self._call_with_retry(messages)
        path.parent.mkdir(parents=True, exist_ok=True)
        payload = asdict(result) | {
            "model": self.model,
            "created": datetime.now().isoformat(timespec="seconds"),
        }
        payload.pop("cached", None)
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=1), "utf-8")
        tmp.replace(path)
        return result

    def _call_with_retry(self, messages: list[dict[str, str]]) -> Completion:
        return self._retry(lambda: self._completion(self.model, messages))

    def _retry(self, fn: Callable[[], Any]) -> Any:
        for attempt in range(MAX_RETRIES + 1):
            self._limiter.wait()
            try:
                self.calls += 1
                return fn()
            except Exception as exc:
                if is_daily_quota(exc):
                    raise QuotaExhausted(str(exc)[:300]) from None
                name = _error_name(exc)
                if name is None or attempt == MAX_RETRIES:
                    raise
                delay = retry_after_seconds(exc)
                if delay is None:
                    delay = min(BACKOFF_MAX, BACKOFF_BASE * 2**attempt)
                logger.warning(
                    "%s, thử lại lần %d sau %.0f giây", name, attempt + 1, delay
                )
                self._sleep(delay)
        raise AssertionError("không tới được")


_VOLATILE_RE = re.compile(r"(?m)^updated:.*$")


def context_hash(text: str) -> str:
    """Hash phần dữ liệu, bỏ dòng 'updated:' (thời điểm chuyển đổi) để cache ổn định."""
    return hashlib.sha256(_VOLATILE_RE.sub("", text).encode("utf-8")).hexdigest()


def answer_key(model: str, mode: str, q: Question, context: str) -> str:
    """Khóa cache câu trả lời. Ba chế độ cũ giữ ĐÚNG dạng khóa của P7b (không thêm phần tử)
    để dùng lại cache; chỉ các chế độ có công cụ thêm TOOLS_VERSION."""
    parts: list[Any] = [
        "answer", PROMPT_VERSION, model, mode, q.file, q.question, context_hash(context),
    ]  # fmt: skip
    if mode in TOOL_MODES:
        parts.append(TOOLS_VERSION)
    return cache_key(*parts)


def cache_key(*parts: Any) -> str:
    raw = json.dumps(parts, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


# ---------------------------------------------------------------------------
# Tách đáp án và chấm điểm

_ANSWER_RE = re.compile(r"ĐÁP\s*ÁN\s*[:：]\s*(.+)", re.IGNORECASE)
_NUMBER_RE = re.compile(r"[-−]?\d[\d.,\s]*\d|[-−]?\d")
INSUFFICIENT = "khong du du lieu"


def extract_answer(response: str) -> str:
    """Lấy phần sau 'ĐÁP ÁN:' cuối cùng; không có thì lấy dòng không trống cuối cùng."""
    text = unicodedata.normalize("NFC", response or "")
    matches = _ANSWER_RE.findall(text)
    if matches:
        value = matches[-1]
    else:
        lines = [ln for ln in text.splitlines() if ln.strip()]
        value = lines[-1] if lines else ""
    return value.strip().strip("*_`").strip()


def normalize_text(s: Any) -> str:
    """Bỏ dấu (đ -> d), chữ thường, bỏ dấu câu thừa, gom khoảng trắng."""
    s = unicodedata.normalize("NFD", str(s)).replace("đ", "d").replace("Đ", "D")
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.lower()
    s = re.sub(r"[\"'“”‘’`*_]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s.strip(" .,;:!?")


def number_candidates(token: str) -> list[float]:
    """Các cách hiểu hợp lý của một chuỗi số (kiểu VN hoặc kiểu Anh)."""
    t = token.replace("−", "-").replace(" ", "").replace(" ", "")
    neg = t.startswith("-")
    t = t.lstrip("-")
    if not t:
        return []
    out: list[str] = []
    dots, commas = t.count("."), t.count(",")
    if dots and commas:
        dec = "." if t.rfind(".") > t.rfind(",") else ","
        th = "," if dec == "." else "."
        out.append(t.replace(th, "").replace(dec, "."))
    elif dots > 1:
        out.append(t.replace(".", ""))
    elif commas > 1:
        out.append(t.replace(",", ""))
    elif dots == 1 or commas == 1:
        sep = "." if dots else ","
        whole, frac = t.split(sep)
        out.append(f"{whole}.{frac}")  # dấu thập phân
        if len(frac) == 3:  # mơ hồ: có thể là phân cách hàng nghìn
            out.append(whole + frac)
    else:
        out.append(t)
    vals = []
    for s in out:
        try:
            v = float(s)
        except ValueError:
            continue
        vals.append(-v if neg else v)
    return vals


def parse_numbers(text: str) -> list[float]:
    """Mọi cách hiểu của số ĐẦU TIÊN trong chuỗi (bỏ qua số đứng trong ngày)."""
    for m in _NUMBER_RE.finditer(text):
        token = m.group(0).strip()
        cands = number_candidates(token)
        if cands:
            return cands
    return []


def parse_date(text: str) -> str | None:
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if m:
        y, mo, d = m.groups()
    else:
        m = re.search(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", text)
        if not m:
            return None
        d, mo, y = m.groups()
    try:
        return date(int(y), int(mo), int(d)).isoformat()
    except ValueError:
        return None


def split_list(text: str) -> list[str]:
    sep = ";" if ";" in text else ("\n" if "\n" in text else ",")
    items = [normalize_text(x) for x in text.split(sep)]
    return [x for x in items if x]


@dataclass
class Score:
    correct: bool
    method: str  # rule | llm | none
    reason: str = ""


def rule_score(q: Question, extracted: str) -> Score | None:
    """Chấm bằng luật. None = chưa kết luận được (cần LLM chấm)."""
    norm = normalize_text(extracted)
    if not norm or INSUFFICIENT in norm:
        return Score(False, "rule", "không có đáp án / báo không đủ dữ liệu")
    at = q.answer_type
    if at in ("number", "percent"):
        cands = parse_numbers(extracted)
        if at == "percent" and "%" not in extracted:
            # 0.853 cũng là cách viết đúng của 85.3%
            cands = cands + [c * 100 for c in cands if abs(c) <= 1]
        tol = float(q.tolerance or 0) + 1e-9
        gold = float(q.answer)
        ok = any(abs(c - gold) <= tol for c in cands)
        return Score(ok, "rule", "" if ok else f"số đọc được {cands} ≠ {gold}")
    if at == "date":
        got = parse_date(extracted)
        if got is not None:
            ok = got == str(q.answer)
            return Score(ok, "rule", "" if ok else f"ngày {got} ≠ {q.answer}")
        return None
    if at == "list":
        gold_set = {normalize_text(x) for x in q.answer}
        if set(split_list(extracted)) == gold_set:
            return Score(True, "rule")
        return None
    if norm == normalize_text(q.answer):
        return Score(True, "rule")
    return None


def gold_text(q: Question) -> str:
    if q.answer_type == "list":
        return "; ".join(map(str, q.answer))
    if q.answer_type == "percent":
        return f"{q.answer}%"
    return str(q.answer)


def parse_judge(text: str) -> Score:
    m = re.search(r"\{.*\}", text or "", re.DOTALL)
    if m:
        try:
            data = json.loads(m.group(0))
            return Score(bool(data.get("correct")), "llm", str(data.get("reason", "")))
        except json.JSONDecodeError:
            pass
    ok = bool(re.search(r'"correct"\s*:\s*true', text or "", re.IGNORECASE))
    return Score(ok, "llm", f"không đọc được JSON: {(text or '')[:100]}")


# ---------------------------------------------------------------------------
# Một lượt chạy

RESULT_FIELDS = [
    "id", "mode", "split", "correct", "tokens_in", "tokens_out", "latency",
    "file", "source", "category", "layout", "answer_type", "gold", "extracted",
    "method", "judge_reason", "truncated", "context_chars", "tool_calls", "error",
    "response",
]  # fmt: skip


@dataclass
class Evaluator:
    client: Client
    builder: ContextBuilder
    judge_client: Client | None = None
    stats: dict[str, int] = field(default_factory=dict)

    def run_one(self, q: Question, mode: str) -> dict[str, Any]:
        row: dict[str, Any] = {
            "id": q.id,
            "mode": mode,
            "split": q.split,
            "file": q.file,
            "source": q.source,
            "category": q.category,
            "layout": "|".join(q.layout),
            "answer_type": q.answer_type,
            "gold": gold_text(q),
        }
        try:
            ctx = self.builder.build(mode, q)
        except Exception as exc:  # noqa: BLE001 - chuyển đổi thất bại: tính là sai
            row |= {"correct": False, "method": "none", "error": f"convert: {exc!r}"}
            row["judge_reason"] = "không chuyển được file"
            return row
        row["truncated"] = ctx.truncated
        row["context_chars"] = len(ctx.text)
        tools = mode in TOOL_MODES
        raw_tools = mode == "raw_csv_tools"
        key = answer_key(self.client.model, mode, q, ctx.text)
        messages = build_messages(
            ctx.text, q.question, tools=tools, raw_tools=raw_tools
        )
        producer = (
            (lambda: self._tools_completion(ctx.document, messages, raw_tools))
            if tools
            else None
        )
        try:
            comp = self.client.complete(key, messages, producer)
        except QuotaExhausted:
            raise
        except Exception as exc:  # noqa: BLE001 - ghi lỗi, không dừng cả lượt chạy
            row["error"] = f"{type(exc).__name__}: {str(exc)[:200]}"
            return row  # correct để trống: không tính vào tỉ lệ
        row |= {
            "tokens_in": comp.tokens_in,
            "tokens_out": comp.tokens_out,
            "latency": round(comp.latency, 3),
            "response": comp.text,
            "tool_calls": comp.tool_calls if tools else "",
        }
        extracted = extract_answer(comp.text)
        row["extracted"] = extracted
        score = rule_score(q, extracted)
        if score is None:
            score = self._judge(q, extracted, comp.text)
        row |= {
            "correct": score.correct,
            "method": score.method,
            "judge_reason": score.reason,
        }
        return row

    def _tools_completion(
        self, document: Any, messages: list[dict[str, str]], raw_tools: bool = False
    ) -> Completion:
        """Chế độ có công cụ: vòng lặp công cụ của lõi (excel2md.ai.tools). raw_tools: công
        cụ đối chứng trên bảng pandas đọc thô (document là NaiveWorkbook)."""
        from excel2md.ai import TOOL_SPEC, run_tool_loop

        spec, execute = TOOL_SPEC, None
        if raw_tools:
            from naive_tools import RAW_TOOL_SPEC, execute_raw

            spec = RAW_TOOL_SPEC

            def execute(name: str, arguments: Any) -> dict:
                return execute_raw(document, name, arguments)

        def call(m: list[dict[str, Any]], tool_specs: list[dict], choice: str) -> Any:
            return self.client.call_raw(
                messages=m,
                tools=tool_specs,
                tool_choice=choice,
                temperature=TEMPERATURE,
                allowed_openai_params=["temperature"],
            )

        started = time.perf_counter()
        run = run_tool_loop(document, messages, call, tool_spec=spec, execute=execute)
        return Completion(
            run.text,
            run.input_tokens,
            run.output_tokens,
            time.perf_counter() - started,
            tool_calls=len(run.calls),
        )

    def _judge(self, q: Question, extracted: str, response: str) -> Score:
        client = self.judge_client or self.client
        prompt = JUDGE_PROMPT.format(
            question=q.question,
            gold=gold_text(q),
            extracted=extracted,
            response=response,
        )
        key = cache_key(
            "judge", JUDGE_VERSION, client.model, q.id, gold_text(q), response
        )
        try:
            comp = client.complete(key, [{"role": "user", "content": prompt}])
        except QuotaExhausted:
            raise
        except Exception as exc:  # noqa: BLE001 - ghi lỗi, không dừng cả lượt chạy
            return Score(False, "none", f"lỗi khi chấm: {type(exc).__name__}")
        return parse_judge(comp.text)


def model_slug(model: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "-", model.split("/")[-1])


def results_path(model: str, day: date | None = None) -> Path:
    day = day or date.today()
    return RESULTS_DIR / f"{day.isoformat()}_{model_slug(model)}.csv"


def write_results(path: Path, rows: list[dict[str, Any]]) -> None:
    """Gộp với file cũ (cùng id + mode thì thay bằng dòng mới), sắp theo id rồi mode."""
    merged: dict[tuple[str, str], dict[str, Any]] = {}
    if path.exists():
        with path.open(encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                merged[(r["id"], r["mode"])] = r
    for r in rows:
        k = (r["id"], r["mode"])
        old = merged.get(k)
        # Dòng lỗi (chưa chấm được) không ghi đè dòng cũ đã chấm
        if (
            r.get("correct") in (None, "")
            and old
            and old.get("correct") not in (None, "")
        ):
            continue
        merged[k] = r
    path.parent.mkdir(parents=True, exist_ok=True)
    order = {m: i for i, m in enumerate(MODES)}
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=RESULT_FIELDS, extrasaction="ignore")
        w.writeheader()
        for k in sorted(merged, key=lambda k: (k[0], order.get(k[1], 9))):
            w.writerow({f: merged[k].get(f, "") for f in RESULT_FIELDS})


def select_questions(
    questions: list[Question], split: str, ids: list[str] | None, limit: int | None
) -> list[Question]:
    qs = [q for q in questions if split == "all" or q.split == split]
    if ids:
        wanted = set(ids)
        qs = [q for q in qs if q.id in wanted]
    return qs[:limit] if limit else qs


def run(
    questions: list[Question],
    modes: list[str],
    evaluator: Evaluator,
    workers: int = 1,
    on_row: Callable[[dict[str, Any]], None] | None = None,
) -> tuple[list[dict[str, Any]], bool]:
    """Chạy mọi (câu, chế độ). Trả (các dòng kết quả, có bị dừng vì hết hạn mức không)."""
    jobs = [(q, m) for q in questions for m in modes]
    rows: list[dict[str, Any]] = []
    stopped = False
    with ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
        futures = {pool.submit(evaluator.run_one, q, m): (q, m) for q, m in jobs}
        for fut in as_completed(futures):
            if fut.cancelled():  # bị hủy sau khi hết hạn mức
                continue
            try:
                row = fut.result()
            except QuotaExhausted as exc:
                if not stopped:
                    logger.error("Hết hạn mức theo ngày, dừng: %s", exc)
                stopped = True
                for f in futures:
                    f.cancel()
                continue
            rows.append(row)
            if on_row:
                on_row(row)
    return rows, stopped


def summarize(rows: list[dict[str, Any]]) -> str:
    lines = []
    for mode in MODES:
        rs = [r for r in rows if r["mode"] == mode]
        scored = [r for r in rs if r.get("correct") not in (None, "")]
        if not rs:
            continue
        ok = sum(1 for r in scored if r["correct"] in (True, "True"))
        tin = [
            int(r["tokens_in"]) for r in scored if r.get("tokens_in") not in (None, "")
        ]
        avg = sum(tin) / len(tin) if tin else 0
        lines.append(
            f"{mode:<15} đúng {ok}/{len(scored)} = {ok / max(1, len(scored)):.1%}"
            f"  (lỗi {len(rs) - len(scored)}, token vào TB {avg:,.0f})"
        )
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Chạy đánh giá ExcelMind (P7b)")
    p.add_argument("--split", default="dev", choices=["dev", "test", "all"])
    p.add_argument("--modes", default=",".join(MODES))
    p.add_argument(
        "--model", default=None, help=f"mặc định EXCEL2MD_MODEL hoặc {DEFAULT_MODEL}"
    )
    p.add_argument("--judge-model", default=None, help="mặc định = --model")
    p.add_argument(
        "--ids", default=None, help="chỉ chạy các id này (ngăn cách bằng dấu phẩy)"
    )
    p.add_argument("--limit", type=int, default=None)
    p.add_argument("--rpm", type=float, default=DEFAULT_RPM)
    p.add_argument("--workers", type=int, default=1)
    p.add_argument(
        "--offline", action="store_true", help="chỉ dùng cache, không gọi model"
    )
    p.add_argument("--out", type=Path, default=None)
    p.add_argument("-v", "--verbose", action="store_true")
    args = p.parse_args(argv)

    logging.basicConfig(
        level=logging.INFO if args.verbose else logging.WARNING,
        format="%(asctime)s %(levelname)s %(message)s",
        datefmt="%H:%M:%S",
    )
    for name in ("LiteLLM", "litellm", "httpx"):
        logging.getLogger(name).setLevel(logging.WARNING)
    from excel2md.ai.config import load_env

    load_env()
    model = args.model or os.environ.get("EXCEL2MD_MODEL", "").strip() or DEFAULT_MODEL
    modes = [m.strip() for m in args.modes.split(",") if m.strip()]
    bad = [m for m in modes if m not in MODES]
    if bad:
        p.error(f"chế độ không hợp lệ: {bad}; chọn trong {MODES}")
    ids = [x.strip() for x in args.ids.split(",")] if args.ids else None
    questions = select_questions(load_questions(), args.split, ids, args.limit)
    if not questions:
        p.error("không có câu hỏi nào khớp")

    client = Client(model, rpm=args.rpm, offline=args.offline)
    judge = (
        Client(args.judge_model, rpm=args.rpm, offline=args.offline)
        if args.judge_model
        else client
    )
    evaluator = Evaluator(client, ContextBuilder(model), judge)
    out = args.out or results_path(model)
    total = len(questions) * len(modes)
    print(
        f"Model {model}: {len(questions)} câu × {len(modes)} chế độ = {total} lượt",
        file=sys.stderr,
    )

    done = 0
    lock = threading.Lock()

    def progress(row: dict[str, Any]) -> None:
        nonlocal done
        with lock:
            done += 1
            mark = (
                "lỗi"
                if row.get("correct") in (None, "")
                else ("đúng" if row["correct"] else "sai")
            )
            print(
                f"[{done}/{total}] {row['id']} {row['mode']}: {mark}", file=sys.stderr
            )

    rows, stopped = run(questions, modes, evaluator, args.workers, progress)
    write_results(out, rows)
    print(summarize(rows), file=sys.stderr)
    print(
        f"Đã ghi {out} ({len(rows)} dòng mới, {client.calls} lần gọi model)",
        file=sys.stderr,
    )
    if stopped:
        print(
            "DỪNG vì hết hạn mức theo ngày; chạy lại lệnh sau để tiếp tục từ cache.",
            file=sys.stderr,
        )
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
