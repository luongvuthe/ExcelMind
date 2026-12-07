"""Bước (a): tạo dữ liệu gốc dạng bảng phẳng (ground truth) cho 6 lĩnh vực.

Mỗi hàm make_* trả về Dataset gồm DataFrame (cột là khóa nội bộ), mô tả cột (tên cột
1/2/3 tầng, tên gọi tự nhiên trong câu hỏi, kiểu, công thức) và bảng phụ cho sheet thứ 2.
Cột tính toán (formula) được tính bằng đúng biểu thức sẽ ghi vào Excel.
"""

from __future__ import annotations

import string
from dataclasses import dataclass, field
from datetime import date, timedelta

import numpy as np
import pandas as pd
from common import round_half_up, split_sizes, unique_names

NUMERIC_KINDS = {"int", "money", "float", "percent"}


@dataclass
class Col:
    key: str
    flat: str  # tên cột khi tiêu đề 1 tầng
    natural: str  # cách người dùng gọi cột trong câu hỏi
    kind: str  # text | code | date | int | money | float | percent
    role: str = "value"  # id | key | group | category | value
    h2: tuple[str, ...] | None = None  # tiêu đề 2 tầng (None = flat)
    h3: tuple[str, ...] | None = None  # tiêu đề 3 tầng (None = h2)
    summable: bool = False  # cộng được (dòng cộng nhóm dùng SUM)
    formula: str | None = None  # biểu thức theo khóa cột, ví dụ "{a}*0.4+{b}*0.6"
    round: int | None = None  # làm tròn kết quả công thức (ROUND của Excel)
    total: str | None = (
        None  # dòng tổng: "sum" | "row" (dùng lại công thức dòng) | None
    )
    decimals: int = 0  # số chữ số thập phân khi hiển thị (phần trăm: theo đơn vị %)
    unit: str = ""  # đơn vị đọc trong câu hỏi: "đồng", "triệu đồng"

    def header(self, levels: int) -> tuple[str, ...]:
        if levels == 1:
            return (self.flat,)
        h2 = self.h2 or (self.flat,)
        if levels == 2:
            return h2
        return self.h3 or h2

    @property
    def total_mode(self) -> str | None:
        if self.total:
            return self.total
        return "sum" if self.summable else None

    @property
    def numeric(self) -> bool:
        return self.kind in NUMERIC_KINDS


@dataclass
class Aux:
    """Bảng phụ theo nhóm (sheet thứ 2) dùng cho câu hỏi cross_sheet."""

    sheet: str
    cols: list[Col]
    df: (
        pd.DataFrame
    )  # cột: khóa nhóm (trùng khóa cột group của bảng chính), person, ...
    role: str  # "giáo viên chủ nhiệm"
    verb: str  # "chủ nhiệm"
    num: str | None = None  # khóa cột số để so với số liệu bảng chính
    agg: tuple[str, ...] | None = None  # ("sum", khóa cột) | ("count",)
    agg_natural: str = ""


@dataclass
class Dataset:
    domain: str
    domain_vn: str
    slug: str  # tên file
    sheet: str
    title: str  # tên báo cáo
    org: tuple[str, str]  # (cơ quan chủ quản, đơn vị lập)
    unit_note: str
    period: str
    cols: list[Col]
    df: pd.DataFrame
    entity: str  # "sinh viên"
    key_phrase: str  # "sinh viên {k}"
    group_phrase: str  # "lớp {g}"
    group_label: str  # "lớp"
    group_title: str  # tiêu đề từng bảng khi tách nhiều bảng: "Lớp {g}"
    aux: Aux
    groups: list[str] = field(default_factory=list)

    def col(self, key: str) -> Col:
        return next(c for c in self.cols if c.key == key)

    @property
    def key_col(self) -> Col:
        return next(c for c in self.cols if c.role == "key")

    @property
    def group_col(self) -> Col:
        return next(c for c in self.cols if c.role == "group")

    def kp(self, k: str) -> str:
        return self.key_phrase.format(k=k)

    def gp(self, g: str) -> str:
        return self.group_phrase.format(g=g)


def formula_keys(col: Col) -> list[str]:
    """Các khóa cột được công thức tham chiếu."""
    return [f for _, f, _, _ in string.Formatter().parse(col.formula or "") if f]


def eval_formula(col: Col, values: dict) -> float:
    """Tính công thức của cột từ các giá trị cùng dòng (giống Excel)."""
    expr = col.formula.format(**{k: repr(float(values[k])) for k in formula_keys(col)})
    val = eval(expr)
    if col.round is not None:
        val = round_half_up(val, col.round)
    if col.kind in ("int", "money"):
        val = round(val)
    return val


def apply_formulas(df: pd.DataFrame, cols: list[Col]) -> pd.DataFrame:
    for c in cols:
        if c.formula:
            df[c.key] = [eval_formula(c, row) for row in df.to_dict("records")]
    return df


def _pick_groups(rng, pool: list[str], k: int) -> list[str]:
    idx = sorted(rng.choice(len(pool), size=min(k, len(pool)), replace=False))
    return [pool[i] for i in idx]


def _rand_date(rng, start: date, end: date) -> date:
    return start + timedelta(days=int(rng.integers(0, (end - start).days + 1)))


# ---------------------------------------------------------------- bảng điểm
CLASSES = ["K66CA", "K66CB", "K66CC", "K66CD", "K67CA", "K67CB", "K67CC", "K67CD"]
FACULTIES = [
    "Công nghệ thông tin",
    "Điện tử viễn thông",
    "Vật lý kỹ thuật",
    "Cơ học kỹ thuật",
]


def make_grades(rng, n: int, n_groups: int) -> Dataset:
    def score_col(hk: int, part: str, part_nat: str) -> Col:
        return Col(
            f"hk{hk}_{part}", f"{part_nat} HK{hk}", f"điểm {part_nat.lower()} học kỳ {hk}",
            "float", h2=(f"Học kỳ {hk}", part_nat),
            h3=("Kết quả học tập", f"Học kỳ {hk}", part_nat), decimals=1,
        )  # fmt: skip

    def total_col(hk: int) -> Col:
        return Col(
            f"hk{hk}_tk", f"Tổng kết HK{hk}", f"điểm tổng kết học kỳ {hk}", "float",
            h2=(f"Học kỳ {hk}", "Tổng kết"), h3=("Kết quả học tập", f"Học kỳ {hk}", "Tổng kết"),
            formula=f"{{hk{hk}_gk}}*0.4+{{hk{hk}_ck}}*0.6", round=2, decimals=2,
        )  # fmt: skip

    cols = [
        Col("ma", "Mã SV", "mã sinh viên", "code", role="id"),
        Col("ten", "Họ và tên", "họ tên", "text", role="key"),
        Col("ns", "Ngày sinh", "ngày sinh", "date"),
        Col("lop", "Lớp", "lớp", "text", role="group"),
        score_col(1, "gk", "Giữa kỳ"), score_col(1, "ck", "Cuối kỳ"), total_col(1),
        score_col(2, "gk", "Giữa kỳ"), score_col(2, "ck", "Cuối kỳ"), total_col(2),
        Col("xl", "Xếp loại", "xếp loại", "text", role="category"),
    ]  # fmt: skip
    groups = _pick_groups(rng, CLASSES, n_groups)
    sizes = split_sizes(rng, n, len(groups))
    names = unique_names(rng, n + len(groups))
    people, names = names[: len(groups)], names[len(groups) :]
    rows, i = [], 0
    for g, size in zip(groups, sizes, strict=True):
        year = 2003 + int(g[1:3]) - 65
        prefix = f"{year - 1982}020"
        for j in range(size):
            ability = rng.normal(6.9, 1.1)

            def sc() -> float:
                return float(np.clip(round(ability + rng.normal(0, 0.9), 1), 0, 10))  # noqa: B023

            rows.append(
                {
                    "ma": f"{prefix}{CLASSES.index(g) + 1}{j + 1:03d}",
                    "ten": names[i],
                    "ns": _rand_date(rng, date(year, 1, 1), date(year, 12, 31)),
                    "lop": g,
                    "hk1_gk": sc(),
                    "hk1_ck": sc(),
                    "hk2_gk": sc(),
                    "hk2_ck": sc(),
                }
            )
            i += 1
    df = pd.DataFrame(rows)
    for c in cols:
        if c.key not in df:
            df[c.key] = None
    apply_formulas(df, cols)

    def rank(r) -> str:
        m = (r["hk1_tk"] + r["hk2_tk"]) / 2
        if m >= 9:
            return "Xuất sắc"
        if m >= 8:
            return "Giỏi"
        if m >= 6.5:
            return "Khá"
        if m >= 5:
            return "Trung bình"
        return "Yếu"

    df["xl"] = df.apply(rank, axis=1)
    df = df[[c.key for c in cols]]
    aux_cols = [
        Col("lop", "Lớp", "lớp", "text", role="group"),
        Col("gv", "Giáo viên chủ nhiệm", "giáo viên chủ nhiệm", "text", role="key"),
        Col("khoa", "Khoa", "khoa", "text"),
        Col("phong", "Phòng học", "phòng học", "text"),
    ]
    aux_df = pd.DataFrame(
        {
            "lop": groups,
            "gv": people,
            "khoa": [FACULTIES[int(rng.integers(len(FACULTIES)))] for _ in groups],
            "phong": [
                f"{int(rng.integers(101, 310))}-E{int(rng.integers(1, 6))}"
                for _ in groups
            ],
        }
    )
    return Dataset(
        "grades", "Bảng điểm sinh viên", "bang_diem", "Bảng điểm",
        "BẢNG ĐIỂM TỔNG HỢP NĂM HỌC 2024-2025",
        ("ĐẠI HỌC QUỐC GIA HÀ NỘI", "TRƯỜNG ĐẠI HỌC CÔNG NGHỆ"),
        "Thang điểm: 10", "Năm học 2024-2025", cols, df,
        "sinh viên", "sinh viên {k}", "lớp {g}", "lớp", "Lớp {g}",
        Aux("Thông tin lớp", aux_cols, aux_df, "giáo viên chủ nhiệm", "chủ nhiệm"),
        groups,
    )  # fmt: skip


# ---------------------------------------------------------------- bảng lương
DEPARTMENTS = [
    "Kế toán", "Nhân sự", "Kinh doanh", "Kỹ thuật", "Hành chính", "Marketing",
    "Chăm sóc khách hàng", "Công nghệ thông tin",
]  # fmt: skip
SALARY = {
    "Trưởng phòng": (180, 250),
    "Phó phòng": (140, 180),
    "Chuyên viên": (90, 140),
    "Nhân viên": (60, 100),
}  # đơn vị 100.000 đồng


def make_payroll(rng, n: int, n_groups: int) -> Dataset:
    money = {"kind": "money", "summable": True, "unit": "đồng"}
    cols = [
        Col("ma", "Mã NV", "mã nhân viên", "code", role="id"),
        Col("ten", "Họ và tên", "họ tên", "text", role="key"),
        Col("pb", "Phòng ban", "phòng ban", "text", role="group"),
        Col("cv", "Chức vụ", "chức vụ", "text", role="category"),
        Col("nvl", "Ngày vào làm", "ngày vào làm", "date"),
        Col("nc", "Ngày công", "số ngày công", "int"),
        Col("lcb", "Lương cơ bản", "lương cơ bản", h2=("Thu nhập", "Lương cơ bản"),
            h3=("Các khoản (đồng)", "Thu nhập", "Lương cơ bản"), **money),
        Col("pc", "Phụ cấp", "phụ cấp", h2=("Thu nhập", "Phụ cấp"),
            h3=("Các khoản (đồng)", "Thu nhập", "Phụ cấp"), **money),
        Col("th", "Thưởng", "tiền thưởng", h2=("Thu nhập", "Thưởng"),
            h3=("Các khoản (đồng)", "Thu nhập", "Thưởng"), **money),
        Col("bh", "BHXH (10,5%)", "tiền đóng BHXH", h2=("Khấu trừ", "BHXH (10,5%)"),
            h3=("Các khoản (đồng)", "Khấu trừ", "BHXH (10,5%)"), **money),
        Col("tl", "Thực lĩnh", "lương thực lĩnh", h2=("Thực lĩnh",),
            h3=("Các khoản (đồng)", "Thực lĩnh"),
            formula="{lcb}+{pc}+{th}-{bh}", **money),
    ]  # fmt: skip
    groups = _pick_groups(rng, DEPARTMENTS, n_groups)
    sizes = split_sizes(rng, n, len(groups))
    names = unique_names(rng, n + len(groups))
    people, names = names[: len(groups)], names[len(groups) :]
    rows, i = [], 0
    for g, size in zip(groups, sizes, strict=True):
        for j in range(size):
            if j == 0:
                cv = "Trưởng phòng"
            elif j == 1:
                cv = "Phó phòng"
            else:
                cv = "Chuyên viên" if rng.random() < 0.4 else "Nhân viên"
            lo, hi = SALARY[cv]
            lcb = int(rng.integers(lo, hi + 1)) * 100_000
            rows.append(
                {
                    "ma": f"NV{i + 1:04d}",
                    "ten": names[i],
                    "pb": g,
                    "cv": cv,
                    "nvl": _rand_date(rng, date(2012, 1, 1), date(2025, 6, 30)),
                    "nc": int(rng.choice([26, 26, 25, 24, 23, 22, 21, 20])),
                    "lcb": lcb,
                    "pc": int(rng.integers(5, 31)) * 100_000,
                    "th": int(rng.integers(0, 51)) * 100_000,
                    "bh": lcb * 105 // 1000,
                }
            )
            i += 1
    df = pd.DataFrame(rows)
    apply_formulas(df, cols)
    df = df[[c.key for c in cols]]
    counts = df.groupby("pb").size()
    aux_cols = [
        Col("pb", "Phòng ban", "phòng ban", "text", role="group"),
        Col(
            "pgd",
            "Phó giám đốc phụ trách",
            "phó giám đốc phụ trách",
            "text",
            role="key",
        ),
        Col("vt", "Vị trí", "vị trí", "text"),
        Col("db", "Định biên (người)", "định biên", "int"),
    ]
    aux_df = pd.DataFrame(
        {
            "pb": groups,
            "pgd": people,
            "vt": [f"Tầng {int(rng.integers(2, 12))}" for _ in groups],
            "db": [int(counts[g]) + int(rng.integers(1, 6)) for g in groups],
        }
    )
    return Dataset(
        "payroll", "Chấm công và lương", "bang_luong", "Bảng lương",
        "BẢNG THANH TOÁN TIỀN LƯƠNG THÁNG 10/2025",
        ("CÔNG TY CỔ PHẦN THƯƠNG MẠI AN PHÁT", "PHÒNG KẾ TOÁN"),
        "Đơn vị tính: đồng", "Tháng 10 năm 2025", cols, df,
        "nhân viên", "nhân viên {k}", "phòng {g}", "phòng", "Phòng {g}",
        Aux("Phòng ban", aux_cols, aux_df, "phó giám đốc phụ trách", "phụ trách",
            num="db", agg=("count",), agg_natural="số nhân viên hiện có"),
        groups,
    )  # fmt: skip


# ---------------------------------------------------------------- doanh thu
REGIONS = {
    "Miền Bắc": [
        "Cầu Giấy", "Đống Đa", "Hoàn Kiếm", "Long Biên", "Hà Đông", "Thanh Xuân",
        "Hải Phòng", "Hạ Long", "Bắc Ninh", "Nam Định", "Thái Nguyên",
    ],
    "Miền Trung": [
        "Đà Nẵng", "Huế", "Vinh", "Thanh Hóa", "Quy Nhơn", "Nha Trang", "Hội An",
        "Đồng Hới", "Buôn Ma Thuột", "Đà Lạt",
    ],
    "Miền Nam": [
        "Quận 1", "Quận 3", "Bình Thạnh", "Tân Bình", "Gò Vấp", "Thủ Đức", "Biên Hòa",
        "Thủ Dầu Một", "Cần Thơ", "Vũng Tàu", "Long Xuyên",
    ],
}  # fmt: skip
STORE_TYPES = {
    "Siêu thị mini": (800, 1500),
    "Cửa hàng": (300, 800),
    "Đại lý": (100, 400),
}


def make_revenue(rng, n: int, n_groups: int) -> Dataset:
    month_cols = [
        Col(
            f"t{m}",
            f"Tháng {m} (tr.đ)",
            f"doanh thu tháng {m}",
            "int",
            h2=(f"Quý {(m - 1) // 3 + 1}", f"Tháng {m}"),
            h3=(
                "Doanh thu 6 tháng đầu năm 2025 (triệu đồng)",
                f"Quý {(m - 1) // 3 + 1}",
                f"Tháng {m}",
            ),
            summable=True,
            unit="triệu đồng",
        )
        for m in range(1, 7)
    ]
    cols = [
        Col("cn", "Chi nhánh", "chi nhánh", "text", role="key"),
        Col("kv", "Khu vực", "khu vực", "text", role="group"),
        Col("lh", "Loại hình", "loại hình", "text", role="category"),
        Col("nkt", "Ngày khai trương", "ngày khai trương", "date"),
        *month_cols,
        Col("tong", "Tổng 6 tháng (tr.đ)", "tổng doanh thu 6 tháng", "int",
            h2=("Tổng 6 tháng",), h3=("Doanh thu 6 tháng đầu năm 2025 (triệu đồng)", "Tổng 6 tháng"),
            formula="+".join(f"{{t{m}}}" for m in range(1, 7)), total="sum",
            summable=True, unit="triệu đồng"),
    ]  # fmt: skip
    groups = _pick_groups(rng, list(REGIONS), n_groups)
    cap_per = [len(REGIONS[g]) for g in groups]
    n = min(n, sum(cap_per))
    sizes = split_sizes(rng, n, len(groups))
    # cân lại nếu nhóm vượt sức chứa
    for _ in range(10):
        for k in range(len(sizes)):
            if sizes[k] > cap_per[k]:
                over = sizes[k] - cap_per[k]
                sizes[k] = cap_per[k]
                sizes[(k + 1) % len(sizes)] += over
    rows = []
    for g, size in zip(groups, sizes, strict=True):
        picks = sorted(rng.choice(len(REGIONS[g]), size=size, replace=False))
        for p in picks:
            lh = list(STORE_TYPES)[int(rng.choice(3, p=[0.3, 0.5, 0.2]))]
            lo, hi = STORE_TYPES[lh]
            base = rng.uniform(lo, hi)
            row = {
                "cn": f"Chi nhánh {REGIONS[g][p]}",
                "kv": g,
                "lh": lh,
                "nkt": _rand_date(rng, date(2015, 1, 1), date(2023, 12, 31)),
            }
            for m in range(1, 7):
                row[f"t{m}"] = round(base * rng.uniform(0.8, 1.2))
            rows.append(row)
    df = pd.DataFrame(rows)
    apply_formulas(df, cols)
    df = df[[c.key for c in cols]]
    sums = df.groupby("kv")["tong"].sum()
    aux_cols = [
        Col("kv", "Khu vực", "khu vực", "text", role="group"),
        Col("gd", "Giám đốc khu vực", "giám đốc khu vực", "text", role="key"),
        Col("ct", "Chỉ tiêu 6 tháng (triệu đồng)", "chỉ tiêu doanh thu 6 tháng", "int",
            unit="triệu đồng"),
    ]  # fmt: skip
    aux_df = pd.DataFrame(
        {
            "kv": groups,
            "gd": unique_names(rng, len(groups)),
            "ct": [int(round(sums[g] * rng.uniform(0.85, 1.15), -2)) for g in groups],
        }
    )
    return Dataset(
        "revenue", "Doanh thu chi nhánh theo tháng", "doanh_thu", "Doanh thu",
        "BÁO CÁO DOANH THU CÁC CHI NHÁNH 6 THÁNG ĐẦU NĂM 2025",
        ("CÔNG TY TNHH BÁN LẺ PHƯƠNG NAM", "PHÒNG KINH DOANH"),
        "Đơn vị tính: triệu đồng", "Từ tháng 1 đến tháng 6 năm 2025", cols, df,
        "chi nhánh", "{k}", "khu vực {g}", "khu vực", "Khu vực {g}",
        Aux("Chỉ tiêu khu vực", aux_cols, aux_df, "giám đốc khu vực", "phụ trách",
            num="ct", agg=("sum", "tong"), agg_natural="tổng doanh thu 6 tháng thực tế"),
        groups,
    )  # fmt: skip


# ---------------------------------------------------------------- tồn kho
MATERIALS = {
    "Thiết bị điện": [
        (
            "Dây điện",
            "mét",
            ["1.5mm", "2.5mm", "4mm", "6mm"],
            (8, 35),
            ["Cadivi", "Trần Phú", "LiOA", "Daphaco"],
        ),
        (
            "Ổ cắm",
            "cái",
            ["2 lỗ", "3 lỗ", "4 lỗ", "6 lỗ"],
            (45, 180),
            ["Panasonic", "Sino", "Schneider", "LiOA"],
        ),
        (
            "Bóng đèn LED",
            "cái",
            ["9W", "12W", "18W", "24W", "36W"],
            (35, 150),
            ["Rạng Đông", "Điện Quang", "Philips"],
        ),
        (
            "Aptomat",
            "cái",
            ["10A", "16A", "20A", "32A", "40A", "63A"],
            (80, 350),
            ["Panasonic", "Schneider", "Sino", "LS"],
        ),
        (
            "Công tắc",
            "cái",
            ["đơn", "đôi", "ba"],
            (20, 80),
            ["Panasonic", "Sino", "Schneider"],
        ),
        (
            "Quạt trần",
            "cái",
            ["3 cánh", "5 cánh"],
            (900, 2500),
            ["Panasonic", "Mỹ Phong", "Vinawind"],
        ),
    ],
    "Văn phòng phẩm": [
        (
            "Giấy in A4",
            "ram",
            ["70gsm", "80gsm"],
            (60, 95),
            ["Double A", "IK Plus", "Paper One"],
        ),
        (
            "Bút bi",
            "hộp",
            ["xanh", "đỏ", "đen"],
            (40, 90),
            ["Thiên Long", "Hồng Hà", "Bến Nghé"],
        ),
        (
            "Bút dạ quang",
            "hộp",
            ["vàng", "xanh lá", "hồng", "cam"],
            (60, 150),
            ["Thiên Long", "Stabilo", "Deli"],
        ),
        ("Bìa hồ sơ", "cái", ["A4", "F4"], (3, 15), ["Plus", "Deli", "Kingjim"]),
        (
            "Sổ ghi chép",
            "quyển",
            ["100 trang", "200 trang", "300 trang"],
            (15, 60),
            ["Hồng Hà", "Campus", "Klong"],
        ),
        (
            "Kẹp giấy",
            "hộp",
            ["nhỏ", "vừa", "lớn"],
            (8, 30),
            ["Deli", "Plus", "Kw-trio"],
        ),
        (
            "Mực in",
            "hộp",
            ["12A", "35A", "78A", "85A"],
            (250, 900),
            ["HP", "Canon", "Brother"],
        ),
        (
            "File còng",
            "cái",
            ["5cm", "7cm", "10cm"],
            (30, 70),
            ["Kingjim", "Plus", "Thiên Long"],
        ),
    ],
    "Vật tư xây dựng": [
        (
            "Xi măng",
            "bao",
            ["PCB30", "PCB40"],
            (75, 110),
            ["Hà Tiên", "Vicem Hoàng Thạch", "Nghi Sơn", "Bút Sơn"],
        ),
        (
            "Thép cuộn",
            "kg",
            ["phi 6", "phi 8", "phi 10"],
            (15, 22),
            ["Hòa Phát", "Việt Nhật", "Pomina"],
        ),
        (
            "Thép thanh",
            "cây",
            ["D10", "D12", "D14", "D16", "D18", "D20"],
            (90, 450),
            ["Hòa Phát", "Việt Nhật", "Pomina", "Việt Úc"],
        ),
        (
            "Gạch ốp",
            "m2",
            ["30x60", "60x60", "80x80"],
            (120, 450),
            ["Viglacera", "Đồng Tâm", "Prime", "Taicera"],
        ),
        (
            "Sơn nước",
            "thùng",
            ["5 lít", "18 lít"],
            (350, 2500),
            ["Dulux", "Jotun", "Nippon", "Kova"],
        ),
        (
            "Ống nhựa",
            "mét",
            ["phi 21", "phi 27", "phi 34", "phi 60", "phi 90"],
            (8, 90),
            ["Tiền Phong", "Bình Minh", "Dekko"],
        ),
    ],
    "Hóa chất": [
        (
            "Cồn",
            "lít",
            ["70 độ", "90 độ", "96 độ"],
            (25, 60),
            ["Đức Giang", "Xilong", "Vietchem"],
        ),
        (
            "Nước cất",
            "lít",
            ["1 lần", "2 lần"],
            (8, 20),
            ["Đức Giang", "Xilong", "Merck"],
        ),
        (
            "Axit HCl",
            "lít",
            ["10%", "32%", "36%"],
            (20, 70),
            ["Đức Giang", "Xilong", "Merck"],
        ),
        (
            "Axit H2SO4",
            "lít",
            ["50%", "98%"],
            (25, 90),
            ["Đức Giang", "Xilong", "Merck"],
        ),
        (
            "Natri hydroxit",
            "kg",
            ["dạng hạt", "dạng vảy"],
            (25, 55),
            ["Đức Giang", "Xilong", "Vietchem"],
        ),
        (
            "Javen",
            "can",
            ["5 lít", "20 lít"],
            (40, 160),
            ["Đức Giang", "Vietchem", "Gift"],
        ),
        (
            "Clo viên",
            "kg",
            ["70%", "90%"],
            (60, 140),
            ["Vietchem", "Aquafit", "Hóa chất Sài Gòn"],
        ),
    ],
    "Dụng cụ cơ khí": [
        (
            "Mũi khoan",
            "bộ",
            ["4mm", "6mm", "8mm", "10mm", "12mm"],
            (30, 250),
            ["Bosch", "Makita", "Total", "Stanley"],
        ),
        (
            "Cờ lê",
            "cái",
            ["10", "12", "14", "17", "19", "22"],
            (25, 120),
            ["Stanley", "Kingtony", "Asaki", "Total"],
        ),
        (
            "Tua vít",
            "bộ",
            ["4 món", "6 món", "8 món"],
            (60, 300),
            ["Stanley", "Bosch", "Total"],
        ),
        (
            "Đá cắt",
            "viên",
            ["100mm", "125mm", "180mm", "355mm"],
            (8, 60),
            ["Hải Dương", "Bosch", "Makita"],
        ),
        (
            "Bulong",
            "kg",
            ["M8", "M10", "M12", "M16", "M20"],
            (35, 70),
            ["Thành Đạt", "Đông Á", "Vinafix"],
        ),
        (
            "Que hàn",
            "kg",
            ["2.5mm", "3.2mm", "4.0mm"],
            (40, 80),
            ["Kim Tín", "Việt Đức", "Nam Triệu"],
        ),
    ],
}  # (mặt hàng, ĐVT, quy cách, khoảng giá nghìn đồng, hãng)


def material_capacity() -> int:
    return sum(
        len(s) * len(b) for items in MATERIALS.values() for _, _, s, _, b in items
    )


def make_inventory(rng, n: int, n_groups: int) -> Dataset:
    qty = {"kind": "int", "summable": True}
    cols = [
        Col("ma", "Mã VT", "mã vật tư", "code", role="id"),
        Col("ten", "Tên vật tư", "tên vật tư", "text", role="key"),
        Col("nhom", "Nhóm vật tư", "nhóm vật tư", "text", role="group"),
        Col("dvt", "ĐVT", "đơn vị tính", "text", role="category"),
        Col("dg", "Đơn giá (đồng)", "đơn giá", "money", unit="đồng"),
        Col("td", "Tồn đầu kỳ", "số lượng tồn đầu kỳ", h2=("Số lượng", "Tồn đầu kỳ"),
            h3=("Nhập - xuất - tồn", "Số lượng", "Tồn đầu kỳ"), **qty),
        Col("nh", "Nhập trong kỳ", "số lượng nhập trong kỳ", h2=("Số lượng", "Nhập trong kỳ"),
            h3=("Nhập - xuất - tồn", "Số lượng", "Nhập trong kỳ"), **qty),
        Col("xu", "Xuất trong kỳ", "số lượng xuất trong kỳ", h2=("Số lượng", "Xuất trong kỳ"),
            h3=("Nhập - xuất - tồn", "Số lượng", "Xuất trong kỳ"), **qty),
        Col("tc", "Tồn cuối kỳ", "số lượng tồn cuối kỳ", h2=("Số lượng", "Tồn cuối kỳ"),
            h3=("Nhập - xuất - tồn", "Số lượng", "Tồn cuối kỳ"),
            formula="{td}+{nh}-{xu}", total="sum", **qty),
        Col("gt", "Giá trị tồn cuối (đồng)", "giá trị tồn cuối kỳ", "money",
            h2=("Giá trị tồn cuối (đồng)",), h3=("Nhập - xuất - tồn", "Giá trị tồn cuối (đồng)"),
            formula="{tc}*{dg}", total="sum", summable=True, unit="đồng"),
    ]  # fmt: skip
    groups = _pick_groups(rng, list(MATERIALS), n_groups)
    pools = {}
    for g in groups:
        pools[g] = [
            (it, unit, spec, b, pr)
            for it, unit, specs, pr, brands in MATERIALS[g]
            for spec in specs
            for b in brands
        ]
    caps = [len(pools[g]) for g in groups]
    n = min(n, sum(caps))
    sizes = split_sizes(rng, n, len(groups))
    for _ in range(10):
        for k in range(len(sizes)):
            if sizes[k] > caps[k]:
                over = sizes[k] - caps[k]
                sizes[k] = caps[k]
                sizes[(k + 1) % len(sizes)] += over
    rows, i = [], 0
    for g, size in zip(groups, sizes, strict=True):
        picks = sorted(rng.choice(len(pools[g]), size=size, replace=False))
        for p in picks:
            it, unit, spec, brand, (lo, hi) = pools[g][p]
            td = int(rng.integers(0, 300))
            nh = int(rng.integers(0, 250))
            rows.append(
                {
                    "ma": f"VT{i + 1:04d}",
                    "ten": f"{it} {brand} {spec}",
                    "nhom": g,
                    "dvt": unit,
                    "dg": int(rng.integers(lo * 2, hi * 2 + 1)) * 500,
                    "td": td,
                    "nh": nh,
                    "xu": int(rng.integers(0, td + nh + 1)),
                }
            )
            i += 1
    df = pd.DataFrame(rows)
    apply_formulas(df, cols)
    df = df[[c.key for c in cols]]
    sums = df.groupby("nhom")["gt"].sum()
    aux_cols = [
        Col("nhom", "Nhóm vật tư", "nhóm vật tư", "text", role="group"),
        Col("tk", "Thủ kho phụ trách", "thủ kho phụ trách", "text", role="key"),
        Col("kho", "Vị trí kho", "vị trí kho", "text"),
        Col("hm", "Hạn mức tồn kho (đồng)", "hạn mức tồn kho", "money", unit="đồng"),
    ]
    aux_df = pd.DataFrame(
        {
            "nhom": groups,
            "tk": unique_names(rng, len(groups)),
            "kho": [f"Kho {'ABC'[k % 3]}{k + 1}" for k in range(len(groups))],
            "hm": [int(round(sums[g] * rng.uniform(0.9, 1.4), -6)) for g in groups],
        }
    )
    return Dataset(
        "inventory", "Tồn kho vật tư", "ton_kho", "Nhập xuất tồn",
        "BÁO CÁO NHẬP - XUẤT - TỒN KHO VẬT TƯ QUÝ III/2025",
        ("CÔNG TY CỔ PHẦN XÂY LẮP HƯNG THỊNH", "KHO VẬT TƯ TRUNG TÂM"),
        "Đơn vị tính: theo ĐVT; giá trị: đồng", "Quý III năm 2025", cols, df,
        "vật tư", "vật tư {k}", "nhóm {g}", "nhóm vật tư", "Nhóm: {g}",
        Aux("Kho", aux_cols, aux_df, "thủ kho", "phụ trách",
            num="hm", agg=("sum", "gt"), agg_natural="tổng giá trị tồn cuối kỳ thực tế"),
        groups,
    )  # fmt: skip


# ---------------------------------------------------------------- ngân sách
UNITS = {
    "Khối Đào tạo": [
        "Khoa Công nghệ thông tin", "Khoa Điện tử viễn thông", "Khoa Cơ học kỹ thuật",
        "Khoa Vật lý kỹ thuật", "Khoa Kinh tế", "Khoa Ngoại ngữ", "Khoa Toán - Tin",
    ],
    "Khối Quản lý": [
        "Phòng Đào tạo", "Phòng Tổ chức cán bộ", "Phòng Kế hoạch - Tài chính",
        "Phòng Hành chính - Quản trị", "Phòng Công tác sinh viên", "Phòng Thanh tra",
    ],
    "Khối Nghiên cứu - Dịch vụ": [
        "Viện Công nghệ thông tin", "Viện Trí tuệ nhân tạo", "Trung tâm Thông tin - Thư viện",
        "Phòng Khoa học công nghệ", "Trung tâm Ngoại ngữ",
    ],
}  # fmt: skip


def make_budget(rng, n: int, n_groups: int) -> Dataset:
    money = {"kind": "int", "summable": True, "unit": "triệu đồng"}
    top = "Kinh phí năm 2025 (triệu đồng)"
    cols = [
        Col("dv", "Đơn vị", "đơn vị", "text", role="key"),
        Col("khoi", "Khối", "khối", "text", role="group"),
        Col("kh_tx", "KH chi thường xuyên", "kế hoạch chi thường xuyên",
            h2=("Kế hoạch", "Chi thường xuyên"), h3=(top, "Kế hoạch", "Chi thường xuyên"), **money),
        Col("kh_dt", "KH chi đầu tư", "kế hoạch chi đầu tư",
            h2=("Kế hoạch", "Chi đầu tư"), h3=(top, "Kế hoạch", "Chi đầu tư"), **money),
        Col("kh_tong", "Tổng kế hoạch", "tổng kinh phí kế hoạch",
            h2=("Kế hoạch", "Tổng"), h3=(top, "Kế hoạch", "Tổng"),
            formula="{kh_tx}+{kh_dt}", total="sum", **money),
        Col("th_tx", "TH chi thường xuyên", "thực hiện chi thường xuyên",
            h2=("Thực hiện", "Chi thường xuyên"), h3=(top, "Thực hiện", "Chi thường xuyên"), **money),
        Col("th_dt", "TH chi đầu tư", "thực hiện chi đầu tư",
            h2=("Thực hiện", "Chi đầu tư"), h3=(top, "Thực hiện", "Chi đầu tư"), **money),
        Col("th_tong", "Tổng thực hiện", "tổng kinh phí thực hiện",
            h2=("Thực hiện", "Tổng"), h3=(top, "Thực hiện", "Tổng"),
            formula="{th_tx}+{th_dt}", total="sum", **money),
        Col("tl", "Tỉ lệ thực hiện", "tỉ lệ thực hiện", "percent",
            h2=("Tỉ lệ thực hiện",), h3=("Tỉ lệ thực hiện",),
            formula="{th_tong}/{kh_tong}", round=3, total="row", decimals=1),
    ]  # fmt: skip
    groups = _pick_groups(rng, list(UNITS), n_groups)
    caps = [len(UNITS[g]) for g in groups]
    n = min(n, sum(caps))
    sizes = split_sizes(rng, n, len(groups))
    for _ in range(10):
        for k in range(len(sizes)):
            if sizes[k] > caps[k]:
                over = sizes[k] - caps[k]
                sizes[k] = caps[k]
                sizes[(k + 1) % len(sizes)] += over
    rows = []
    for g, size in zip(groups, sizes, strict=True):
        picks = sorted(rng.choice(len(UNITS[g]), size=size, replace=False))
        for p in picks:
            kh_tx = int(rng.integers(8, 90)) * 100
            kh_dt = int(rng.integers(0, 50)) * 100
            rows.append(
                {
                    "dv": UNITS[g][p],
                    "khoi": g,
                    "kh_tx": kh_tx,
                    "kh_dt": kh_dt,
                    "th_tx": round(kh_tx * rng.uniform(0.75, 1.03)),
                    "th_dt": round(kh_dt * rng.uniform(0.4, 1.0)),
                }
            )
    df = pd.DataFrame(rows)
    for c in cols:
        if c.key not in df:
            df[c.key] = None
    apply_formulas(df, cols)
    df = df[[c.key for c in cols]]
    sums = df.groupby("khoi")["th_tong"].sum()
    aux_cols = [
        Col("khoi", "Khối", "khối", "text", role="group"),
        Col("ph", "Phó hiệu trưởng phụ trách", "phó hiệu trưởng phụ trách", "text", role="key"),
        Col("dtg", "Dự toán được giao (triệu đồng)", "dự toán được giao", "int",
            unit="triệu đồng"),
    ]  # fmt: skip
    aux_df = pd.DataFrame(
        {
            "khoi": groups,
            "ph": unique_names(rng, len(groups)),
            "dtg": [int(round(sums[g] * rng.uniform(1.0, 1.3), -2)) for g in groups],
        }
    )
    return Dataset(
        "budget", "Ngân sách theo khoa/phòng", "ngan_sach", "Kinh phí",
        "BÁO CÁO TÌNH HÌNH THỰC HIỆN KINH PHÍ NĂM 2025",
        ("ĐẠI HỌC QUỐC GIA HÀ NỘI", "TRƯỜNG ĐẠI HỌC CÔNG NGHỆ"),
        "Đơn vị tính: triệu đồng", "Năm 2025", cols, df,
        "đơn vị", "{k}", "{g}", "khối", "{g}",
        Aux("Lãnh đạo phụ trách", aux_cols, aux_df, "phó hiệu trưởng phụ trách", "phụ trách",
            num="dtg", agg=("sum", "th_tong"), agg_natural="tổng kinh phí thực hiện"),
        groups,
    )  # fmt: skip


# ---------------------------------------------------------------- khảo sát
WARDS = {
    "Cầu Giấy": ["Dịch Vọng", "Dịch Vọng Hậu", "Mai Dịch", "Nghĩa Đô", "Nghĩa Tân", "Quan Hoa", "Trung Hòa", "Yên Hòa"],
    "Đống Đa": ["Cát Linh", "Hàng Bột", "Khâm Thiên", "Kim Liên", "Láng Hạ", "Ô Chợ Dừa", "Quốc Tử Giám", "Trung Liệt"],
    "Ba Đình": ["Cống Vị", "Điện Biên", "Đội Cấn", "Giảng Võ", "Kim Mã", "Liễu Giai", "Ngọc Hà", "Trúc Bạch"],
    "Thanh Xuân": ["Khương Đình", "Khương Trung", "Nhân Chính", "Phương Liệt", "Thanh Xuân Bắc", "Thanh Xuân Trung", "Thượng Đình", "Hạ Đình"],
    "Hoàn Kiếm": ["Hàng Bạc", "Hàng Bông", "Hàng Đào", "Hàng Trống", "Lý Thái Tổ", "Phan Chu Trinh", "Tràng Tiền", "Cửa Nam"],
}  # fmt: skip


def make_survey(rng, n: int, n_groups: int) -> Dataset:
    cnt = {"kind": "int", "summable": True}
    top = "Kết quả khảo sát"
    cols = [
        Col("px", "Phường", "phường", "text", role="key"),
        Col("qh", "Quận", "quận", "text", role="group"),
        Col("nks", "Ngày khảo sát", "ngày khảo sát", "date"),
        Col("ph", "Số phiếu phát ra", "số phiếu phát ra", h2=("Số phiếu", "Phát ra"),
            h3=(top, "Số phiếu", "Phát ra"), **cnt),
        Col("tv", "Số phiếu thu về", "số phiếu thu về", h2=("Số phiếu", "Thu về"),
            h3=(top, "Số phiếu", "Thu về"), **cnt),
        Col("rhl", "Rất hài lòng", "số phiếu rất hài lòng", h2=("Mức độ hài lòng (phiếu)", "Rất hài lòng"),
            h3=(top, "Mức độ hài lòng (phiếu)", "Rất hài lòng"), **cnt),
        Col("hl", "Hài lòng", "số phiếu hài lòng", h2=("Mức độ hài lòng (phiếu)", "Hài lòng"),
            h3=(top, "Mức độ hài lòng (phiếu)", "Hài lòng"), **cnt),
        Col("bt", "Bình thường", "số phiếu đánh giá bình thường",
            h2=("Mức độ hài lòng (phiếu)", "Bình thường"),
            h3=(top, "Mức độ hài lòng (phiếu)", "Bình thường"), **cnt),
        Col("khl", "Không hài lòng", "số phiếu không hài lòng",
            h2=("Mức độ hài lòng (phiếu)", "Không hài lòng"),
            h3=(top, "Mức độ hài lòng (phiếu)", "Không hài lòng"), **cnt),
        Col("tl", "Tỉ lệ hài lòng", "tỉ lệ hài lòng", "percent",
            h2=("Tỉ lệ hài lòng",), h3=(top, "Tỉ lệ hài lòng"),
            formula="({rhl}+{hl})/{tv}", round=3, total="row", decimals=1),
    ]  # fmt: skip
    groups = _pick_groups(rng, list(WARDS), n_groups)
    caps = [len(WARDS[g]) for g in groups]
    n = min(n, sum(caps))
    sizes = split_sizes(rng, n, len(groups))
    for _ in range(10):
        for k in range(len(sizes)):
            if sizes[k] > caps[k]:
                over = sizes[k] - caps[k]
                sizes[k] = caps[k]
                sizes[(k + 1) % len(sizes)] += over
    rows = []
    for g, size in zip(groups, sizes, strict=True):
        picks = sorted(rng.choice(len(WARDS[g]), size=size, replace=False))
        for p in picks:
            ph = int(rng.integers(15, 61)) * 10
            tv = round(ph * rng.uniform(0.75, 0.98))
            probs = rng.dirichlet([7, 8, 3.5, 1.5])
            parts = rng.multinomial(tv, probs)
            rows.append(
                {
                    "px": f"Phường {WARDS[g][p]}",
                    "qh": g,
                    "nks": _rand_date(rng, date(2025, 9, 1), date(2025, 10, 31)),
                    "ph": ph,
                    "tv": tv,
                    "rhl": int(parts[0]),
                    "hl": int(parts[1]),
                    "bt": int(parts[2]),
                    "khl": int(parts[3]),
                }
            )
    df = pd.DataFrame(rows)
    df["tl"] = None
    apply_formulas(df, cols)
    df = df[[c.key for c in cols]]
    sums = df.groupby("qh")["tv"].sum()
    aux_cols = [
        Col("qh", "Quận", "quận", "text", role="group"),
        Col("cb", "Cán bộ phụ trách", "cán bộ phụ trách", "text", role="key"),
        Col("ct", "Chỉ tiêu số phiếu", "chỉ tiêu số phiếu", "int"),
    ]
    aux_df = pd.DataFrame(
        {
            "qh": groups,
            "cb": unique_names(rng, len(groups)),
            "ct": [int(round(sums[g] * rng.uniform(1.0, 1.25), -1)) for g in groups],
        }
    )
    return Dataset(
        "survey", "Kết quả khảo sát", "khao_sat", "Khảo sát",
        "KẾT QUẢ KHẢO SÁT MỨC ĐỘ HÀI LÒNG CỦA NGƯỜI DÂN VỀ DỊCH VỤ HÀNH CHÍNH CÔNG",
        ("UBND THÀNH PHỐ HÀ NỘI", "SỞ NỘI VỤ"),
        "Đơn vị tính: phiếu", "Tháng 9 - 10 năm 2025", cols, df,
        "phường", "{k}", "quận {g}", "quận", "Quận {g}",
        Aux("Cán bộ phụ trách", aux_cols, aux_df, "cán bộ phụ trách", "phụ trách",
            num="ct", agg=("sum", "tv"), agg_natural="tổng số phiếu thu về"),
        groups,
    )  # fmt: skip


MAKERS = {
    "grades": make_grades,
    "payroll": make_payroll,
    "revenue": make_revenue,
    "inventory": make_inventory,
    "budget": make_budget,
    "survey": make_survey,
}
MAX_GROUPS = {
    "grades": 8,
    "payroll": 8,
    "revenue": 3,
    "inventory": 5,
    "budget": 3,
    "survey": 5,
}
LARGE_OK = {"grades", "payroll"}  # đủ khóa (họ tên) không trùng cho 500–2000 dòng
TOTALS_OK = {"payroll", "revenue", "inventory", "budget", "survey"}  # có cột cộng được
