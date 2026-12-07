"""Truy vấn có cấu trúc trên bảng đã làm sạch (CleanTable): lọc, nhóm, tính, sắp xếp.

AI không tự cộng/đếm trên hàng trăm dòng mà gọi công cụ này (function calling); phép tính chạy
bằng Python trên dữ liệu đã chuẩn hóa ở P4 (số thật, ngày ISO, dòng tổng đã đánh dấu), nên không
cộng trùng dòng tổng, không nhầm "1.500.000" với 1.5. Không chạy code tùy ý: truy vấn là JSON.

Truy vấn (dict):
    sheet: tên sheet (bỏ trống = sheet đầu tiên có bảng)
    table: số thứ tự bảng trong sheet (1, 2...; mặc định 1) theo "## Bảng n" của ngữ cảnh
    filters: [{column, op, value}] với op: = != > >= < <= contains in (kết hợp AND)
    group_by: tên cột (tùy chọn)
    aggregate: {op: count|sum|mean|min|max|median, column} (tùy chọn)
    sort: {column, desc} (cột hoặc "value" khi có group_by)
    limit: số dòng/nhóm trả về
    columns: các cột cần trả về khi liệt kê dòng (mặc định mọi cột)
Kết quả là dict JSON được (lỗi: {"error": "..."} kèm gợi ý để AI sửa truy vấn).
"""

from __future__ import annotations

import difflib
import math
import re
import statistics
from typing import Any

from excel2md.export import Document, format_value
from excel2md.export.models import SheetDoc
from excel2md.transform import CleanTable, ColumnKind

from .context import normalize

# Số dòng tối đa trả về khi liệt kê (tránh làm ngập ngữ cảnh)
DEFAULT_LIMIT = 30
MAX_LIMIT = 200
# Số dòng nguồn tối đa liệt kê kèm kết quả tính
MAX_SOURCE_ROWS = 50
NUMERIC_KINDS = {
    ColumnKind.INTEGER,
    ColumnKind.NUMBER,
    ColumnKind.PERCENT,
    ColumnKind.CURRENCY,
}
COMPARE_OPS = {"=", "!=", ">", ">=", "<", "<=", "contains", "in"}
AGG_OPS = {"count", "sum", "mean", "min", "max", "median"}

TOOL_SPEC: dict[str, Any] = {
    "type": "function",
    "function": {
        "name": "query_table",
        "description": (
            "Truy vấn một bảng trong file Excel (dữ liệu đã làm sạch, KHÔNG gồm dòng tổng): "
            "lọc dòng, nhóm, đếm/tổng/trung bình/lớn nhất/nhỏ nhất, sắp xếp, liệt kê. Dùng "
            "cho MỌI phép đếm, cộng, trung bình, so sánh nhiều dòng, tìm lớn nhất/nhỏ nhất, "
            "top-k; KHÔNG tự tính nhẩm. Tên cột phải đúng như phần Cấu trúc."
        ),
        "parameters": {
            "type": "object",
            "properties": {
                "sheet": {"type": "string", "description": "Tên sheet"},
                "table": {
                    "type": "integer",
                    "description": "Số thứ tự bảng trong sheet (## Bảng n), mặc định 1",
                },
                "filters": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "column": {"type": "string"},
                            "op": {
                                "type": "string",
                                "enum": sorted(COMPARE_OPS),
                            },
                            "value": {
                                "description": (
                                    "Số (không phân cách hàng nghìn), chữ, ngày "
                                    "yyyy-mm-dd, hoặc danh sách khi op là in. Tỉ lệ phần "
                                    "trăm ghi theo đơn vị % (85.3)."
                                )
                            },
                        },
                        "required": ["column", "op", "value"],
                    },
                },
                "group_by": {"type": "string"},
                "aggregate": {
                    "type": "object",
                    "properties": {
                        "op": {"type": "string", "enum": sorted(AGG_OPS)},
                        "column": {"type": "string"},
                    },
                    "required": ["op"],
                },
                "sort": {
                    "type": "object",
                    "properties": {
                        "column": {
                            "type": "string",
                            "description": 'Tên cột, hoặc "value" để sắp theo kết quả nhóm',
                        },
                        "desc": {"type": "boolean"},
                    },
                    "required": ["column"],
                },
                "limit": {"type": "integer"},
                "columns": {"type": "array", "items": {"type": "string"}},
            },
        },
    },
}


class QueryError(ValueError):
    """Truy vấn sai (cột không có, phép không hợp lệ...): trả cho AI để sửa."""


def ordered_tables(sheet: SheetDoc) -> list[CleanTable]:
    """Các bảng của sheet theo thứ tự in trong Markdown (vị trí trên sheet)."""
    return sorted(sheet.tables, key=lambda t: (t.region.min_row, t.region.min_col))


def find_table(doc: Document, sheet: str | None, table: int | None) -> CleanTable:
    sheets = [s for s in doc.sheets if s.tables]
    if not sheets:
        raise QueryError("File không có bảng nào.")
    if sheet:
        named = [s for s in sheets if normalize(s.name) == normalize(sheet)]
        if not named:
            names = [s.name for s in sheets]
            raise QueryError(f"Không có sheet '{sheet}'. Các sheet có bảng: {names}")
        target = named[0]
    else:
        target = sheets[0]
    tables = ordered_tables(target)
    index = (table or 1) - 1
    if not 0 <= index < len(tables):
        raise QueryError(
            f"Sheet '{target.name}' chỉ có {len(tables)} bảng (đánh số từ 1)."
        )
    return tables[index]


def column_index(table: CleanTable, name: str) -> int:
    """Chỉ số cột theo tên: khớp đúng, rồi khớp sau chuẩn hóa (bỏ dấu, chữ thường)."""
    names = table.column_names
    if name in names:
        return names.index(name)
    norm = [normalize(n) for n in names]
    key = normalize(name).strip()
    if key in norm:
        return norm.index(key)
    contains = [i for i, n in enumerate(norm) if key and key in n]
    if len(contains) == 1:
        return contains[0]
    close = difflib.get_close_matches(key, norm, n=1, cutoff=0.8)
    if close:
        return norm.index(close[0])
    raise QueryError(f"Không có cột '{name}'. Các cột: {names}")


def _to_number(value: Any) -> float:
    if isinstance(value, bool):
        raise QueryError(f"'{value}' không phải số.")
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").rstrip("%")
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", text):  # 1.500.000 hoặc 1.500,5
        text = text.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", text):  # 1,500,000.5
        text = text.replace(",", "")
    else:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        raise QueryError(f"'{value}' không phải số.") from None


def _query_number(value: Any, kind: ColumnKind) -> float:
    """Số trong truy vấn; cột phần trăm nhận đơn vị % (85.3) và đổi về tỉ lệ (0.853)."""
    number = _to_number(value)
    if kind is ColumnKind.PERCENT and abs(number) > 1:
        number /= 100
    return number


def _match(cell: Any, op: str, value: Any, kind: ColumnKind) -> bool:
    if op == "in":
        values = value if isinstance(value, list) else [value]
        return any(_match(cell, "=", v, kind) for v in values)
    if cell is None:
        return op == "!="
    if op == "contains":
        return normalize(str(value)) in normalize(format_value(cell, kind))
    numeric = kind in NUMERIC_KINDS and isinstance(cell, (int, float))
    if numeric:
        a, b = float(cell), _query_number(value, kind)
        eq = math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-9)
    else:
        a = normalize(format_value(cell, kind)).strip()
        b = normalize(str(value)).strip()
        eq = a == b
        if kind is ColumnKind.DATE:
            eq = a.startswith(b) if b else False
    if op == "=":
        return eq
    if op == "!=":
        return not eq
    if not numeric and kind is not ColumnKind.DATE:
        raise QueryError(f"Phép '{op}' chỉ dùng cho cột số hoặc ngày.")
    return {
        ">": a > b,
        ">=": a > b or eq,
        "<": a < b,
        "<=": a < b or eq,
    }[op]


def _display(value: Any, kind: ColumnKind) -> Any:
    """Giá trị trả cho AI: số giữ dạng số (làm tròn), phần trăm theo đơn vị %."""
    if isinstance(value, bool) or value is None:
        return value
    if isinstance(value, (int, float)):
        if kind is ColumnKind.PERCENT:
            return round(value * 100, 6)
        return round(value, 6) if isinstance(value, float) else value
    return value


def _aggregate(op: str, values: list[Any]) -> Any:
    if op == "count":
        return len(values)
    nums = [
        float(v)
        for v in values
        if isinstance(v, (int, float)) and not isinstance(v, bool)
    ]
    if not nums:
        return None
    if op == "sum":
        return sum(nums)
    if op == "mean":
        return sum(nums) / len(nums)
    if op == "median":
        return statistics.median(nums)
    return max(nums) if op == "max" else min(nums)


def run_query(doc: Document, query: dict[str, Any]) -> dict[str, Any]:
    """Chạy truy vấn; lỗi truy vấn trả {"error": ...} để AI sửa và gọi lại."""
    try:
        return _run(doc, query)
    except QueryError as e:
        return {"error": str(e)}


def _run(doc: Document, query: dict[str, Any]) -> dict[str, Any]:
    table = find_table(doc, query.get("sheet"), query.get("table"))
    kinds = [c.kind for c in table.columns]
    totals = set(table.total_indices)
    rows = [i for i in range(len(table.rows)) if i not in totals]

    for f in query.get("filters") or []:
        if not isinstance(f, dict) or "column" not in f:
            raise QueryError("Mỗi điều kiện lọc cần column, op, value.")
        op = str(f.get("op", "=")).strip()
        if op == "==":
            op = "="
        if op not in COMPARE_OPS:
            raise QueryError(
                f"Phép lọc '{op}' không hợp lệ; dùng {sorted(COMPARE_OPS)}."
            )
        j = column_index(table, str(f["column"]))
        rows = [
            i for i in rows if _match(table.rows[i][j], op, f.get("value"), kinds[j])
        ]

    limit = query.get("limit")
    limit = DEFAULT_LIMIT if limit is None else max(1, min(int(limit), MAX_LIMIT))
    agg = query.get("aggregate") or None
    group_by = query.get("group_by") or None
    sort = query.get("sort") or None
    result: dict[str, Any] = {
        "table": f"Sheet {table.sheet_name} / vùng {table.region.ref}",
        "matched_rows": len(rows),
    }

    if agg:
        op = str(agg.get("op", "")).lower()
        if op not in AGG_OPS:
            raise QueryError(f"Phép tính '{op}' không hợp lệ; dùng {sorted(AGG_OPS)}.")
        col = agg.get("column")
        if op != "count" and not col:
            raise QueryError(f"Phép '{op}' cần column.")
        j = column_index(table, str(col)) if col else None
        if j is not None and op != "count" and kinds[j] not in NUMERIC_KINDS:
            raise QueryError(f"Cột '{table.column_names[j]}' không phải cột số.")
        kind = kinds[j] if j is not None else ColumnKind.INTEGER

        def compute(idx: list[int]) -> Any:
            if op == "count":
                return len(idx)
            return _display(_aggregate(op, [table.rows[i][j] for i in idx]), kind)

        label = f"{op}({table.column_names[j] if j is not None else '*'})"
        if group_by:
            g = column_index(table, str(group_by))
            groups: dict[str, list[int]] = {}
            for i in rows:
                groups.setdefault(format_value(table.rows[i][g], kinds[g]), []).append(
                    i
                )
            out = [
                {"group": k, "value": compute(idx), "n_rows": len(idx)}
                for k, idx in groups.items()
            ]
            if sort:
                desc = bool(sort.get("desc"))
                known = [x for x in out if x["value"] is not None]
                known.sort(key=lambda x: x["value"], reverse=desc)
                out = known + [x for x in out if x["value"] is None]
            result |= {
                "aggregate": label,
                "group_by": table.column_names[g],
                "groups": out[:limit],
                "n_groups": len(out),
            }
            return result
        result |= {
            "aggregate": label,
            "value": compute(rows),
            "source_rows": [table.source_rows[i] for i in rows][:MAX_SOURCE_ROWS],
        }
        return result

    if sort:
        s = column_index(table, str(sort.get("column")))
        present = [i for i in rows if table.rows[i][s] is not None]
        missing = [i for i in rows if table.rows[i][s] is None]

        def key(i: int) -> Any:
            v = table.rows[i][s]
            return (
                (0, float(v), "") if isinstance(v, (int, float)) else (1, 0.0, str(v))
            )

        rows = sorted(present, key=key, reverse=bool(sort.get("desc"))) + missing
    wanted = query.get("columns") or table.column_names
    cols = [column_index(table, str(c)) for c in wanted]
    result["rows"] = [
        {"Dòng": table.source_rows[i]}
        | {table.column_names[j]: _display(table.rows[i][j], kinds[j]) for j in cols}
        for i in rows[:limit]
    ]
    if len(rows) > limit:
        result["note"] = (
            f"Chỉ trả {limit}/{len(rows)} dòng đầu; dùng limit hoặc aggregate."
        )
    return result
