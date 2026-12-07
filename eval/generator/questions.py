"""Sinh câu hỏi và TÍNH ĐÁP ÁN BẰNG CODE từ dữ liệu gốc (không có dòng cộng/tổng).

Mỗi loại câu hỏi có nhiều mẫu diễn đạt; ngưỡng so sánh được chọn nằm hẳn giữa hai giá trị
liền nhau trong dữ liệu nên "lớn hơn" và "lớn hơn hoặc bằng" cho cùng đáp án.
"""

from __future__ import annotations

import re

import numpy as np
import pandas as pd
from common import cap, fmt_vn_number, nice_between, round_half_up, to_py
from domains import Col, Dataset

CMP_GT = ["lớn hơn", "trên", "cao hơn", "vượt quá"]
CMP_LT = ["nhỏ hơn", "dưới", "thấp hơn"]


class QuestionGenerator:
    def __init__(self, ds: Dataset, rng: np.random.Generator, with_aux: bool):
        self.ds = ds
        self.rng = rng
        self.df = ds.df
        self.with_aux = with_aux
        self.key = ds.key_col.key
        self.gkey = ds.group_col.key
        self.num_cols = [c for c in ds.cols if c.numeric and c.role == "value"]
        self.cat_col = next((c for c in ds.cols if c.role == "category"), None)
        self.date_cols = [c for c in ds.cols if c.kind == "date"]
        self.focus: Col | None = (
            None  # cột bắt buộc dùng (câu "focus" của file vn_formats/csv)
        )

    # ------------------------------------------------------------ tiện ích
    def pick(self, items):
        return items[int(self.rng.integers(len(items)))]

    def tpl(self, templates: list[str], **kw) -> str:
        s = self.pick(templates).format(**kw)
        return cap(" ".join(s.split()))

    @staticmethod
    def disp(c: Col, v) -> float:
        """Giá trị theo đơn vị người dùng nói (phần trăm nhân 100)."""
        return float(v) * 100 if c.kind == "percent" else float(v)

    def vals(self, c: Col, sub: pd.DataFrame) -> pd.Series:
        return sub[c.key].astype(float) * (100 if c.kind == "percent" else 1)

    @staticmethod
    def qnum(c: Col, x) -> str:
        """Số trong câu hỏi, viết kiểu Việt Nam kèm đơn vị."""
        s = fmt_vn_number(x)
        if c.kind == "percent":
            return s + "%"
        return f"{s} {c.unit}" if c.unit else s

    @staticmethod
    def hint(c: Col) -> str:
        return " (đơn vị: triệu đồng)" if c.unit == "triệu đồng" else ""

    @staticmethod
    def num_answer(c: Col, value: float, agg: str) -> tuple:
        """(đáp án, answer_type, tolerance). agg: exact | sum | avg | diff."""
        atype = "percent" if c.kind == "percent" else "number"
        if agg == "avg":
            if abs(value) >= 1000:
                return int(round_half_up(value, 0)), atype, 1
            v = round_half_up(value, 2)
            return (int(v) if float(v).is_integer() else v), atype, 0.01
        if c.kind in ("int", "money"):
            return round(value), atype, 0
        v = round_half_up(value, 2)
        return (int(v) if float(v).is_integer() else v), atype, 0.01

    def scope(self, p_group: float = 0.6):
        """(nhóm hoặc None, DataFrame con)."""
        if self.rng.random() < p_group:
            g = self.pick(self.ds.groups)
            return g, self.df[self.df[self.gkey] == g]
        return None, self.df

    def scope_words(self, g) -> dict:
        if g is None:
            return {"scope_in": "", "scope_lead": ""}
        return {
            "scope_in": f" thuộc {self.ds.gp(g)}",
            "scope_lead": f"Trong {self.ds.gp(g)}, ",
        }

    def threshold(self, values: pd.Series, lo_q=0.2, hi_q=0.8):
        """Ngưỡng tròn nằm giữa hai giá trị khác nhau liền kề."""
        uniq = np.unique(values.to_numpy())
        if len(uniq) < 3:
            return None
        a = max(0, int(len(uniq) * lo_q))
        b = max(a + 1, int(len(uniq) * hi_q))
        k = int(self.rng.integers(a, min(b, len(uniq) - 1)))
        return nice_between(float(uniq[k]), float(uniq[k + 1]))

    @staticmethod
    def result(
        question, answer, atype, tol, category, rows, cols, aux_groups=None
    ) -> dict:
        # "…là bao nhiêu? (đơn vị: x)" -> "…là bao nhiêu (đơn vị: x)?"; bỏ "tổng tổng"
        question = re.sub(r"([?.]) (\(đơn vị: [^)]+\))$", r" \2\1", question)
        question = re.sub(r"\b([Tt])ổng tổng ", r"\1ổng ", question)
        ev = {"cols": cols}
        if isinstance(rows, (str, dict)):
            ev["rows"] = rows
        else:
            ev["rows"] = [int(r) for r in rows]
        if aux_groups:
            ev["aux_groups"] = [str(g) for g in aux_groups]
        return {
            "question": question,
            "answer": to_py(answer)
            if not isinstance(answer, list)
            else [str(a) for a in answer],
            "answer_type": atype,
            "tolerance": tol,
            "category": category,
            "evidence": ev,
        }

    @staticmethod
    def rows_ref(g) -> str | dict:
        return "all" if g is None else {"group": str(g)}

    # ------------------------------------------------------------ lookup
    def lookup(self):
        ds = self.ds
        i = self.pick(list(self.df.index))
        row = self.df.loc[i]
        cands = (
            self.num_cols * 2
            + self.date_cols
            + ([self.cat_col] if self.cat_col else [])
        )
        cands.append(ds.group_col)
        c = self.focus or self.pick(cands)
        kp = ds.kp(row[self.key])
        nat = ds.group_label if c.role == "group" else c.natural
        kw = {"nat": nat, "kp": kp, "Kp": cap(kp), "Nat": cap(nat)}
        if c.numeric:
            q = self.tpl(
                [
                    "{Nat} của {kp} là bao nhiêu?",
                    "Cho biết {nat} của {kp}.",
                    "{Kp} có {nat} bằng bao nhiêu?",
                    "Tra cứu giúp tôi {nat} của {kp}.",
                ],
                **kw,
            ) + self.hint(c)
            ans, at, tol = self.num_answer(c, self.disp(c, row[c.key]), "exact")
        elif c.kind == "date":
            q = self.tpl(
                [
                    "{Nat} của {kp} là ngày nào?",
                    "Cho biết {nat} của {kp}.",
                    "{Kp} có {nat} là ngày nào?",
                ],
                **kw,
            )
            ans, at, tol = row[c.key].isoformat(), "date", None
        else:
            q = self.tpl(
                [
                    "{Nat} của {kp} là gì?",
                    "Cho biết {nat} của {kp}.",
                    "{Kp} thuộc {nat} nào?",
                ],
                **kw,
            )
            ans, at, tol = str(row[c.key]), "text", None
        return self.result(q, ans, at, tol, "lookup", [i], [self.key, c.key])

    # ------------------------------------------------------------ aggregate
    def aggregate(self):
        ds = self.ds
        c = self.num_col()
        g, sub = self.scope(0.65)
        kw = {"nat": c.natural, "Nat": cap(c.natural), "entity": ds.entity}
        if g is not None:
            kw |= {"gp": ds.gp(g), "Gp": cap(ds.gp(g))}
        vals = self.vals(c, sub)
        if c.summable and self.rng.random() < 0.6:
            templates = (
                [
                    "Tổng {nat} của {gp} là bao nhiêu?",
                    "Tính tổng {nat} của các {entity} thuộc {gp}.",
                    "{Gp} có tổng {nat} là bao nhiêu?",
                ]
                if g is not None
                else [
                    "Tổng {nat} của tất cả các {entity} là bao nhiêu?",
                    "Tính tổng {nat} của toàn bộ {entity}.",
                    "Cộng {nat} của tất cả {entity} lại thì được bao nhiêu?",
                ]
            )
            ans, at, tol = self.num_answer(c, vals.sum(), "sum")
        else:
            templates = (
                [
                    "Trung bình {nat} của các {entity} thuộc {gp} là bao nhiêu?",
                    "{Gp} có {nat} trung bình là bao nhiêu?",
                    "Tính {nat} bình quân của các {entity} ở {gp}.",
                ]
                if g is not None
                else [
                    "{Nat} trung bình của tất cả các {entity} là bao nhiêu?",
                    "Tính trung bình {nat} của toàn bộ {entity}.",
                    "Bình quân mỗi {entity} có {nat} là bao nhiêu?",
                ]
            )
            ans, at, tol = self.num_answer(c, vals.mean(), "avg")
        q = self.tpl(templates, **kw) + self.hint(c)
        return self.result(q, ans, at, tol, "aggregate", self.rows_ref(g), [c.key])

    # ------------------------------------------------------------ count
    def count(self):
        ds = self.ds
        variant = self.pick(
            ["thr", "thr", "cat", "size"] if self.cat_col else ["thr", "thr", "size"]
        )
        if self.focus:
            variant = "thr"
        if variant == "size":
            g = self.pick(ds.groups)
            n = int((self.df[self.gkey] == g).sum())
            q = self.tpl(
                [
                    "{Gp} có bao nhiêu {entity}?",
                    "Đếm số {entity} thuộc {gp}.",
                    "Tổng số {entity} trong {gp} là bao nhiêu?",
                ],
                gp=ds.gp(g), Gp=cap(ds.gp(g)), entity=ds.entity,
            )  # fmt: skip
            return self.result(
                q, n, "number", 0, "count", {"group": str(g)}, [self.key, self.gkey]
            )
        g, sub = self.scope(0.5)
        kw = {"entity": ds.entity} | self.scope_words(g)
        if variant == "cat":
            c = self.cat_col
            v = self.pick(sorted(sub[c.key].unique()))
            n = int((sub[c.key] == v).sum())
            q = self.tpl(
                [
                    "Có bao nhiêu {entity}{scope_in} có {nat} là {v}?",
                    "Đếm số {entity}{scope_in} có {nat} \"{v}\".",
                    "Số {entity}{scope_in} có {nat} là {v} là bao nhiêu?",
                ],
                nat=c.natural, v=v, **kw,
            )  # fmt: skip
            return self.result(
                q, n, "number", 0, "count", self.rows_ref(g), [self.key, c.key]
            )
        c = self.num_col()
        vals = self.vals(c, sub)
        t = self.threshold(vals)
        if t is None:
            return None
        gt = self.rng.random() < 0.6
        n = int((vals > t).sum() if gt else (vals < t).sum())
        cmp = self.pick(CMP_GT if gt else CMP_LT)
        q = self.tpl(
            [
                "Có bao nhiêu {entity}{scope_in} có {nat} {cmp} {t}?",
                "Đếm số {entity}{scope_in} có {nat} {cmp} {t}.",
                "Số {entity}{scope_in} có {nat} {cmp} {t} là bao nhiêu?",
                "{scope_lead}có mấy {entity} có {nat} {cmp} {t}?",
            ],
            nat=c.natural, cmp=cmp, t=self.qnum(c, t), **kw,
        )  # fmt: skip
        return self.result(
            q, n, "number", 0, "count", self.rows_ref(g), [self.key, c.key]
        )

    # ------------------------------------------------------------ compare
    def compare(self):
        ds = self.ds
        variant = self.pick(["extreme", "extreme", "groups", "diff", "pair"])
        c = self.num_col()
        kw = {
            "nat": c.natural,
            "Nat": cap(c.natural),
            "entity": ds.entity,
            "gl": ds.group_label,
        }
        if variant == "extreme":
            g, sub = self.scope(0.5)
            vals = self.vals(c, sub)
            hi = self.rng.random() < 0.6
            best = vals.max() if hi else vals.min()
            if (vals == best).sum() != 1:
                return None
            word = self.pick(
                ["cao nhất", "lớn nhất"] if hi else ["thấp nhất", "nhỏ nhất"]
            )
            q = self.tpl(
                [
                    "{scope_lead}{entity} nào có {nat} {word}?",
                    "Trong các {entity}{scope_in}, {entity} nào có {nat} {word}?",
                    "Cho biết {entity}{scope_in} có {nat} {word}.",
                ],
                word=word, **kw, **self.scope_words(g),
            )  # fmt: skip
            ans = sub.loc[vals.idxmax() if hi else vals.idxmin(), self.key]
            return self.result(
                q, ans, "text", None, "compare", self.rows_ref(g), [self.key, c.key]
            )
        if variant == "groups":
            if len(ds.groups) < 2:
                return None
            g1, g2 = (str(x) for x in self.rng.choice(ds.groups, size=2, replace=False))
            use_sum = c.summable and self.rng.random() < 0.6
            agg = "tổng" if use_sum else "trung bình"
            s1, s2 = (
                self.vals(c, self.df[self.df[self.gkey] == g]).agg(
                    "sum" if use_sum else "mean"
                )
                for g in (g1, g2)
            )
            if abs(s1 - s2) < 0.01:
                return None
            word = self.pick(["lớn hơn", "cao hơn"])
            nat = f"{c.natural} {agg}" if agg == "trung bình" else f"tổng {c.natural}"
            q = self.tpl(
                [
                    "{Gl} nào có {nat2} {word}: {g1} hay {g2}?",
                    "Giữa {gp1} và {gp2}, {gl} nào có {nat2} {word}?",
                    "So sánh {nat2} của {gp1} và {gp2}: bên nào {word}?",
                ],
                nat2=nat, word=word, g1=g1, g2=g2, gp1=ds.gp(g1), gp2=ds.gp(g2),
                Gl=cap(ds.group_label), **kw,
            )  # fmt: skip
            ans = g1 if s1 > s2 else g2
            return self.result(
                q, ans, "text", None, "compare", "all", [self.gkey, c.key]
            )
        i, j = (int(x) for x in self.rng.choice(self.df.index, size=2, replace=False))
        v1, v2 = (
            self.disp(c, self.df.loc[i, c.key]),
            self.disp(c, self.df.loc[j, c.key]),
        )
        if abs(v1 - v2) < 1e-9:
            return None
        if v1 < v2:
            i, j, v1, v2 = j, i, v2, v1
        k1, k2 = ds.kp(self.df.loc[i, self.key]), ds.kp(self.df.loc[j, self.key])
        if variant == "diff":
            q = self.tpl(
                [
                    "{Nat} của {k1} cao hơn {k2} bao nhiêu?",
                    "{K1} hơn {k2} bao nhiêu về {nat}?",
                    "Chênh lệch {nat} giữa {k1} và {k2} là bao nhiêu?",
                ],
                k1=k1, k2=k2, K1=cap(k1), **kw,
            ) + self.hint(c)  # fmt: skip
            ans, at, tol = self.num_answer(c, v1 - v2, "diff")
            return self.result(q, ans, at, tol, "compare", [i, j], [self.key, c.key])
        a, b = (k1, k2) if self.rng.random() < 0.5 else (k2, k1)
        q = self.tpl(
            [
                "Giữa {a} và {b}, {entity} nào có {nat} cao hơn?",
                "{A} hay {b} có {nat} lớn hơn?",
                "So sánh {nat} của {a} với {b}: {entity} nào cao hơn?",
            ],
            a=a, b=b, A=cap(a), **kw,
        )  # fmt: skip
        return self.result(
            q,
            self.df.loc[i, self.key],
            "text",
            None,
            "compare",
            [i, j],
            [self.key, c.key],
        )

    # ------------------------------------------------------------ filter
    def filter(self):
        ds = self.ds
        variant = self.pick(
            ["thr", "thr", "top", "cat"] if self.cat_col else ["thr", "thr", "top"]
        )
        if self.focus:
            variant = self.pick(["thr", "top"])
        g, sub = self.scope(0.5)
        kw = {"entity": ds.entity} | self.scope_words(g)
        if variant == "cat":
            c = self.cat_col
            counts = sub[c.key].value_counts()
            ok = sorted(v for v, n in counts.items() if 1 <= n <= 5)
            if not ok:
                return None
            v = self.pick(ok)
            ans = sub.loc[sub[c.key] == v, self.key].tolist()
            q = self.tpl(
                [
                    "Liệt kê các {entity}{scope_in} có {nat} là {v}.",
                    "Những {entity} nào{scope_in} có {nat} là {v}?",
                    "Kể tên các {entity}{scope_in} có {nat} là {v}.",
                ],
                nat=c.natural, v=v, **kw,
            )  # fmt: skip
            return self.result(
                q, ans, "list", None, "filter", self.rows_ref(g), [self.key, c.key]
            )
        c = self.num_col()
        vals = self.vals(c, sub)
        hi = self.rng.random() < 0.65
        order = vals.sort_values(ascending=not hi, kind="mergesort")
        n = len(order)
        if n < 4:
            return None
        if variant == "top":
            k = int(self.rng.integers(3, min(5, n - 1) + 1))
            if order.iloc[k - 1] == order.iloc[k]:
                return None
            ans = sub.loc[order.index[:k], self.key].tolist()
            word = self.pick(
                ["cao nhất", "lớn nhất"] if hi else ["thấp nhất", "nhỏ nhất"]
            )
            q = self.tpl(
                [
                    "Kể tên {k} {entity}{scope_in} có {nat} {word}.",
                    "Liệt kê {k} {entity}{scope_in} có {nat} {word}.",
                    "{k} {entity} nào{scope_in} có {nat} {word}?",
                ],
                k=k, nat=c.natural, word=word, **kw,
            )  # fmt: skip
            return self.result(
                q, ans, "list", None, "filter", self.rows_ref(g), [self.key, c.key]
            )
        k = int(self.rng.integers(1, min(5, n - 1) + 1))
        a, b = float(order.iloc[k]), float(order.iloc[k - 1])
        t = nice_between(min(a, b), max(a, b))
        if t is None:
            return None
        mask = vals > t if hi else vals < t
        ans = sub.loc[mask[mask].index, self.key].tolist()
        if not 1 <= len(ans) <= 5:
            return None
        cmp = self.pick(CMP_GT if hi else CMP_LT)
        q = self.tpl(
            [
                "Liệt kê các {entity}{scope_in} có {nat} {cmp} {t}.",
                "Những {entity} nào{scope_in} có {nat} {cmp} {t}?",
                "Kể tên các {entity}{scope_in} có {nat} {cmp} {t}.",
            ],
            nat=c.natural, cmp=cmp, t=self.qnum(c, t), **kw,
        )  # fmt: skip
        return self.result(
            q, ans, "list", None, "filter", self.rows_ref(g), [self.key, c.key]
        )

    # ------------------------------------------------------------ cross_sheet
    def cross_sheet(self):
        ds, aux = self.ds, self.ds.aux
        akey = aux.cols[0].key
        pkey = aux.cols[1].key
        person = dict(zip(aux.df[akey], aux.df[pkey], strict=True))
        variants = ["person", "agg", "count"] + (["num", "num"] if aux.num else [])
        variant = self.pick(variants)
        gl = ds.group_label
        kw = {"gl": gl, "Gl": cap(gl), "role": aux.role, "Role": cap(aux.role), "verb": aux.verb,
              "entity": ds.entity}  # fmt: skip
        if variant == "person":
            i = self.pick(list(self.df.index))
            g = self.df.loc[i, self.gkey]
            kp = ds.kp(self.df.loc[i, self.key])
            q = self.tpl(
                [
                    "{Role} của {gl} mà {kp} thuộc về là ai?",
                    "{Kp} thuộc {gl} do ai {verb}?",
                    "Ai là {role} của {gl} có {kp}?",
                ],
                kp=kp, Kp=cap(kp), **kw,
            )  # fmt: skip
            return self.result(
                q,
                person[g],
                "text",
                None,
                "cross_sheet",
                [i],
                [self.key, self.gkey],
                [g],
            )
        g = self.pick(ds.groups)
        p = person[g]
        sub = self.df[self.df[self.gkey] == g]
        if variant == "count":
            q = self.tpl(
                [
                    "Có bao nhiêu {entity} thuộc {gl} do {p} {verb}?",
                    "{Gl} mà {p} {verb} có mấy {entity}?",
                    "Đếm số {entity} trong {gl} do {p} {verb}.",
                ],
                p=p, **kw,
            )  # fmt: skip
            return self.result(
                q,
                len(sub),
                "number",
                0,
                "cross_sheet",
                {"group": str(g)},
                [self.key, self.gkey],
                [g],
            )
        if variant == "agg":
            c = self.pick(self.num_cols)
            vals = self.vals(c, sub)
            if c.summable and self.rng.random() < 0.6:
                tpls = [
                    "Tổng {nat} của các {entity} thuộc {gl} do {p} {verb} là bao nhiêu?",
                    "{Gl} do {p} {verb} có tổng {nat} là bao nhiêu?",
                    "Tính tổng {nat} của {gl} mà {p} là {role}.",
                ]
                ans, at, tol = self.num_answer(c, vals.sum(), "sum")
            else:
                tpls = [
                    "Trung bình {nat} của các {entity} thuộc {gl} do {p} {verb} là bao nhiêu?",
                    "{Gl} mà {p} là {role} có {nat} trung bình là bao nhiêu?",
                    "Tính {nat} bình quân của các {entity} ở {gl} do {p} {verb}.",
                ]
                ans, at, tol = self.num_answer(c, vals.mean(), "avg")
            q = self.tpl(tpls, p=p, nat=c.natural, **kw) + self.hint(c)
            return self.result(
                q, ans, at, tol, "cross_sheet", {"group": str(g)}, [c.key], [g]
            )
        ncol = next(c for c in aux.cols if c.key == aux.num)
        aux_val = float(aux.df.loc[aux.df[akey] == g, aux.num].iloc[0])
        if aux.agg[0] == "count":
            agg_val, cols = float(len(sub)), [self.key]
        else:
            agg_val, cols = float(sub[aux.agg[1]].sum()), [aux.agg[1]]
        q = self.tpl(
            [
                "Chênh lệch giữa {an} của {gp} và {agn} là bao nhiêu?",
                "{Gp} có {agn} chênh lệch bao nhiêu so với {an}?",
                "{An} của {gp} lệch bao nhiêu so với {agn}?",
            ],
            an=ncol.natural, An=cap(ncol.natural), agn=aux.agg_natural, gp=ds.gp(g), Gp=cap(ds.gp(g)),
        ) + self.hint(ncol)  # fmt: skip
        ans, at, tol = self.num_answer(ncol, abs(aux_val - agg_val), "diff")
        return self.result(q, ans, at, tol, "cross_sheet", {"group": str(g)}, cols, [g])

    def num_col(self) -> Col:
        return self.focus or self.pick(self.num_cols)

    def focus_cols(self) -> list[Col]:
        """Cột mà vn_formats/csv viết khác chuẩn: phần trăm, ngày, tiền (đồng/triệu đồng)."""
        return [
            c
            for c in self.ds.cols
            if c.role == "value" and (c.kind in ("percent", "date", "money") or c.unit)
        ]

    def make_focus(self, tries: int = 30) -> dict | None:
        """Câu hỏi bắt buộc dùng một cột phần trăm/ngày/tiền (kiểm tra chuẩn hóa số kiểu VN)."""
        cols = self.focus_cols()
        if not cols:
            return None
        for _ in range(tries):
            self.focus = self.pick(cols)
            if self.focus.kind == "date":
                cat = "lookup"
            else:
                cat = self.pick(["lookup", "aggregate", "count", "compare", "filter"])
            try:
                q = getattr(self, cat)()
            finally:
                self.focus = None
            if q is not None:
                return q
        return None

    def make(self, category: str, tries: int = 30) -> dict | None:
        fn = getattr(self, category)
        for _ in range(tries):
            q = fn()
            if q is not None:
                return q
        return None
