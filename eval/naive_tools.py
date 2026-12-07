"""Công cụ truy vấn ĐỐI CHỨNG cho chế độ raw_csv_tools: cùng ngôn ngữ truy vấn và cùng bộ
chạy (excel2md.ai.query.run_query) với ExcelMind, nhưng bảng được đọc thẳng bằng pandas như
một "agent pandas" thông thường — không qua P2–P4 của ExcelMind:

- mỗi sheet là MỘT bảng: pd.read_excel / pd.read_csv với dòng tiêu đề = header_row (AI tự chọn
  sau khi xem CSV thô, mặc định dòng 1); bỏ dòng trống hoàn toàn;
- kiểu cột theo dtype của pandas: số -> number, ngày -> date, còn lại -> chữ (số kiểu VN trong
  CSV như "1.500.000" vẫn là chữ);
- KHÔNG tách nhiều bảng trong sheet, KHÔNG làm phẳng tiêu đề gộp, KHÔNG đánh dấu dòng tổng.

Như vậy chênh lệch giữa raw_csv_tools và ours_tools_lite đo đúng phần đóng góp của bước hiểu
cấu trúc + làm sạch, khi cả hai cùng có công cụ.
"""

from __future__ import annotations

import copy
import io
import json
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from excel2md.ai.context import normalize
from excel2md.ai.query import TOOL_SPEC, run_query
from excel2md.transform import ColumnKind

RAW_TOOLS_PROMPT = """\
Bạn có công cụ query_table để truy vấn trực tiếp từng sheet. Sheet được đọc bằng pandas: dòng \
header_row (đánh số từ 1 như số dòng trong CSV ở trên, mặc định 1) làm tên cột, các dòng bên \
dưới là dữ liệu; dữ liệu CHƯA được làm sạch (có thể còn dòng tổng, dòng tiêu đề phụ, ô trống, \
số viết dạng chữ). Quy tắc khi dùng công cụ:
- Câu hỏi cần đếm, cộng, trung bình, lớn nhất/nhỏ nhất, xếp hạng/top-k, lọc theo điều kiện số \
hoặc ngày, so sánh giữa các nhóm: PHẢI gọi query_table, KHÔNG tự tính nhẩm từ dữ liệu.
- Tra cứu một giá trị của một dòng cụ thể có thể đọc trực tiếp dữ liệu.
- Chọn header_row đúng dòng tiêu đề của bảng; tên cột phải đúng như pandas đọc được (công cụ \
báo lỗi kèm danh sách cột thì sửa truy vấn và gọi lại). Tự loại dòng tổng bằng điều kiện lọc.
- Lọc chữ bằng op "=" (không phân biệt hoa thường, dấu) hoặc "contains".
"""


def _raw_spec() -> dict[str, Any]:
    spec = copy.deepcopy(TOOL_SPEC)
    fn = spec["function"]
    fn["description"] = (
        "Truy vấn một sheet đọc bằng pandas (dòng header_row làm tên cột; dữ liệu CHƯA làm "
        "sạch, có thể còn dòng tổng): lọc dòng, nhóm, đếm/tổng/trung bình/lớn nhất/nhỏ "
        "nhất, sắp xếp, liệt kê. Dùng cho MỌI phép đếm, cộng, trung bình, so sánh nhiều "
        "dòng, top-k; KHÔNG tự tính nhẩm."
    )
    props = fn["parameters"]["properties"]
    props.pop("table", None)
    props["header_row"] = {
        "type": "integer",
        "description": "Số dòng (từ 1) chứa tên cột của bảng trong sheet, mặc định 1",
    }
    return spec


RAW_TOOL_SPEC = _raw_spec()


@dataclass
class _Region:
    ref: str
    min_row: int = 0
    min_col: int = 0


@dataclass
class NaiveTable:
    """Bảng kiểu CleanTable tối thiểu mà run_query cần (đọc thẳng từ pandas)."""

    sheet_name: str
    column_names: list[str]
    columns: list[Any]
    rows: list[list[Any]]
    source_rows: list[int]
    region: _Region
    total_indices: list[int] = field(default_factory=list)


@dataclass
class _Col:
    name: str
    kind: ColumnKind


@dataclass
class _Sheet:
    name: str
    tables: list[NaiveTable]


@dataclass
class _Doc:
    sheets: list[_Sheet]


def _decode(data: bytes) -> str:
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1258", errors="replace")


def _py(value: Any) -> Any:
    """Giá trị pandas/numpy -> Python; NaN -> None."""
    import pandas as pd

    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if hasattr(value, "item"):
        value = value.item()
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    return value


class NaiveWorkbook:
    """Đọc và cache các bảng pandas của một file theo (sheet, header_row)."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self._lock = threading.Lock()
        self._tables: dict[tuple[str, int], NaiveTable] = {}
        self._csv = path.suffix.lower() == ".csv"
        if self._csv:
            self.sheet_names = [path.stem]
        else:
            import pandas as pd

            with pd.ExcelFile(path) as xf:
                self.sheet_names = [str(s) for s in xf.sheet_names]

    def _read(self, sheet: str, header_row: int):
        import pandas as pd

        if self._csv:
            text = _decode(self.path.read_bytes())
            return pd.read_csv(
                io.StringIO(text), header=header_row - 1, sep=None, engine="python"
            )
        return pd.read_excel(self.path, sheet_name=sheet, header=header_row - 1)

    def table(self, sheet: str, header_row: int) -> NaiveTable:
        key = (sheet, header_row)
        with self._lock:
            if key not in self._tables:
                self._tables[key] = self._build(sheet, header_row)
            return self._tables[key]

    def _build(self, sheet: str, header_row: int) -> NaiveTable:
        import pandas as pd

        df = self._read(sheet, header_row).dropna(how="all")
        names = [str(c) for c in df.columns]
        cols: list[_Col] = []
        for name, dtype in zip(names, df.dtypes, strict=True):
            if pd.api.types.is_bool_dtype(dtype):
                kind = ColumnKind.TEXT
            elif pd.api.types.is_numeric_dtype(dtype):
                kind = ColumnKind.NUMBER
            elif pd.api.types.is_datetime64_any_dtype(dtype):
                kind = ColumnKind.DATE
            else:
                kind = ColumnKind.TEXT
            cols.append(_Col(name, kind))
        rows = []
        for record in df.itertuples(index=False, name=None):
            row = [_py(v) for v in record]
            rows.append(
                [
                    v.date().isoformat()
                    if c.kind is ColumnKind.DATE and hasattr(v, "date")
                    else (str(v) if c.kind is ColumnKind.TEXT and v is not None else v)
                    for v, c in zip(row, cols, strict=True)
                ]
            )
        # Chỉ số pandas (sau dropna) -> số dòng trong sheet: tiêu đề ở header_row
        source = [header_row + 1 + int(i) for i in df.index]
        return NaiveTable(
            sheet_name=sheet,
            column_names=names,
            columns=cols,
            rows=rows,
            source_rows=source,
            region=_Region(f"pandas, tiêu đề ở dòng {header_row}"),
        )


def execute_raw(workbook: NaiveWorkbook, name: str, arguments: str | dict) -> dict:
    """Chạy một lần gọi công cụ đối chứng; lỗi trả {"error": ...} như query_table."""
    if name != "query_table":
        return {"error": f"Không có công cụ '{name}'. Chỉ có query_table."}
    try:
        args = json.loads(arguments) if isinstance(arguments, str) else dict(arguments)
    except (json.JSONDecodeError, TypeError, ValueError):
        return {"error": "Tham số không phải JSON hợp lệ."}
    if not isinstance(args, dict):
        return {"error": "Tham số phải là một object JSON."}
    sheet = args.get("sheet")
    if sheet:
        named = [
            s for s in workbook.sheet_names if normalize(s) == normalize(str(sheet))
        ]
        if not named:
            return {
                "error": f"Không có sheet '{sheet}'. Các sheet: {workbook.sheet_names}"
            }
        sheet = named[0]
    else:
        sheet = workbook.sheet_names[0]
    try:
        value = args.get("header_row")
        header_row = 1 if value is None else int(value)
    except (TypeError, ValueError):
        return {"error": "header_row phải là số nguyên >= 1."}
    if header_row < 1:
        return {"error": "header_row phải là số nguyên >= 1."}
    try:
        table = workbook.table(sheet, header_row)
    except Exception as exc:  # noqa: BLE001 - lỗi đọc của pandas trả cho AI
        return {"error": f"pandas không đọc được sheet: {type(exc).__name__}: {exc}"}
    doc = _Doc([_Sheet(sheet, [table])])
    query = {k: v for k, v in args.items() if k not in ("header_row", "table")}
    query["sheet"] = sheet
    return run_query(doc, query)  # type: ignore[arg-type]
