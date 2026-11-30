"""Sinh các file Excel/CSV mẫu dùng cho test.

Chạy trong core/:  uv run python tests/fixtures/generate_fixtures.py
File được ghi vào cùng thư mục với script. Kết quả luôn giống nhau giữa các lần chạy
(cố định ngày tạo/sửa trong metadata) để git không báo thay đổi giả.
"""

from __future__ import annotations

import csv
import io
import logging
import re
import sys
import unicodedata
import zipfile
from collections.abc import Callable
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

logger = logging.getLogger(__name__)

OUT_DIR = Path(__file__).resolve().parent
FIXED_TIMESTAMP = datetime(2026, 1, 1, 0, 0, 0)

# Dữ liệu dùng chung: danh sách sinh viên
STUDENTS: list[tuple[str, date, str, float]] = [
    ("Nguyễn Văn An", date(2005, 3, 12), "K68-CNTT1", 8.25),
    ("Trần Thị Bình", date(2005, 7, 1), "K68-CNTT1", 7.5),
    ("Lê Hoàng Cường", date(2004, 11, 23), "K68-CNTT2", 6.75),
    ("Phạm Thị Dung", date(2005, 1, 30), "K68-CNTT2", 9.0),
    ("Hoàng Đức Em", date(2005, 9, 9), "K68-ĐTVT", 5.5),
    ("Vũ Thị Phương", date(2005, 5, 17), "K68-ĐTVT", 8.0),
    ("Đặng Quốc Giang", date(2004, 12, 2), "K68-CNTT1", 7.25),
    ("Bùi Thị Hạnh", date(2005, 2, 14), "K68-CNTT2", 6.0),
]

# Dữ liệu dùng chung: danh mục hàng hóa (cho CSV)
PRODUCTS: list[tuple[str, str, str, int, int]] = [
    ("HH001", "Bút bi Thiên Long", "Hộp", 25, 85000),
    ("HH002", "Giấy in A4 Double A", "Ram", 40, 92000),
    ("HH003", "Sổ tay bìa da", "Quyển", 15, 45000),
    ("HH004", "Kẹp giấy inox", "Hộp", 60, 12000),
    ("HH005", "Mực máy in Canon", "Hộp", 8, 650000),
    ("HH006", "Bìa hồ sơ nhựa", "Chiếc", 120, 5500),
]


def _new_workbook() -> Workbook:
    """Tạo workbook với metadata cố định."""
    wb = Workbook()
    wb.properties.creator = "ExcelMind fixtures"
    wb.properties.created = FIXED_TIMESTAMP
    wb.properties.modified = FIXED_TIMESTAMP
    return wb


_MODIFIED_RE = re.compile(rb"(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)")


MIN_COL_WIDTH = 8
MAX_COL_WIDTH = 45
NUMBER_COL_WIDTH = 16  # đủ cho số có phân cách hàng nghìn và ngày dd/mm/yyyy


def _autofit_columns(ws) -> None:
    """Đặt độ rộng cột theo nội dung để mở bằng Excel không hiện '########'.

    Bỏ qua ô gộp ngang (tiêu đề trải nhiều cột) để không làm cột quá rộng.
    """
    merged = {
        (r, c)
        for rng in ws.merged_cells.ranges
        if rng.max_col > rng.min_col
        for r in range(rng.min_row, rng.max_row + 1)
        for c in range(rng.min_col, rng.max_col + 1)
    }
    widths: dict[str, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None or (cell.row, cell.column) in merged:
                continue
            if isinstance(cell.value, str) and not cell.value.startswith("="):
                need = len(cell.value) + 2
            else:
                need = NUMBER_COL_WIDTH
            letter = cell.column_letter
            widths[letter] = max(widths.get(letter, MIN_COL_WIDTH), need)
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = min(width, MAX_COL_WIDTH)


def _save(wb: Workbook, path: Path) -> None:
    """Lưu workbook với thời gian cố định.

    openpyxl luôn ghi giờ hiện tại vào dcterms:modified và vào header zip,
    nên ghi lại file zip với mốc cố định để kết quả giống hệt giữa các lần chạy.
    """
    for ws in wb.worksheets:
        _autofit_columns(ws)
    raw = io.BytesIO()
    wb.save(raw)
    stamp = FIXED_TIMESTAMP.strftime("%Y-%m-%dT%H:%M:%SZ").encode()
    out = io.BytesIO()
    with (
        zipfile.ZipFile(raw) as src,
        zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst,
    ):
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "docProps/core.xml":
                data = _MODIFIED_RE.sub(rb"\g<1>" + stamp + rb"\g<2>", data)
            fixed = zipfile.ZipInfo(
                info.filename, date_time=FIXED_TIMESTAMP.timetuple()[:6]
            )
            fixed.compress_type = zipfile.ZIP_DEFLATED
            dst.writestr(fixed, data)
    path.write_bytes(out.getvalue())


def _bold_row(ws, row: int, min_col: int, max_col: int) -> None:
    for col in range(min_col, max_col + 1):
        ws.cell(row=row, column=col).font = Font(bold=True)


def make_simple(path: Path) -> None:
    """Bảng chuẩn bắt đầu từ A1."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Sinh viên"
    ws.append(["STT", "Họ và tên", "Ngày sinh", "Lớp", "Điểm TB"])
    _bold_row(ws, 1, 1, 5)
    for i, (name, dob, cls, score) in enumerate(STUDENTS, start=1):
        ws.append([i, name, dob, cls, score])
        ws.cell(row=i + 1, column=3).number_format = "dd/mm/yyyy"
        ws.cell(row=i + 1, column=5).number_format = "0.00"
    _save(wb, path)


def make_offset(path: Path) -> None:
    """Bảng bắt đầu từ ô C5, phía trên và bên trái trống."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Nhân viên"
    header = ["Mã NV", "Họ và tên", "Phòng ban", "Lương cơ bản"]
    rows = [
        ("NV01", "Nguyễn Thị Lan", "Kế toán", 12500000),
        ("NV02", "Trần Văn Minh", "Kỹ thuật", 15000000),
        ("NV03", "Lê Thị Ngọc", "Nhân sự", 11000000),
        ("NV04", "Phạm Văn Ôn", "Kỹ thuật", 16500000),
        ("NV05", "Đỗ Thị Quỳnh", "Kinh doanh", 13200000),
    ]
    start_row, start_col = 5, 3
    for j, h in enumerate(header):
        ws.cell(row=start_row, column=start_col + j, value=h).font = Font(bold=True)
    for i, r in enumerate(rows, start=1):
        for j, v in enumerate(r):
            c = ws.cell(row=start_row + i, column=start_col + j, value=v)
            if j == 3:
                c.number_format = "#,##0"
    _save(wb, path)


def make_merged_header(path: Path) -> None:
    """Tiêu đề 2 tầng: Học kỳ 1 > Giữa kỳ / Cuối kỳ, Học kỳ 2 > Giữa kỳ / Cuối kỳ."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Bảng điểm"
    center = Alignment(horizontal="center", vertical="center")
    ws["A1"] = "STT"
    ws["B1"] = "Họ và tên"
    ws["C1"] = "Học kỳ 1"
    ws["E1"] = "Học kỳ 2"
    ws["C2"] = "Giữa kỳ"
    ws["D2"] = "Cuối kỳ"
    ws["E2"] = "Giữa kỳ"
    ws["F2"] = "Cuối kỳ"
    ws.merge_cells("A1:A2")
    ws.merge_cells("B1:B2")
    ws.merge_cells("C1:D1")
    ws.merge_cells("E1:F1")
    for row in ws.iter_rows(min_row=1, max_row=2, min_col=1, max_col=6):
        for c in row:
            c.font = Font(bold=True)
            c.alignment = center
    scores = [
        (7.0, 8.0, 7.5, 8.5),
        (6.5, 7.0, 8.0, 7.5),
        (9.0, 8.5, 9.5, 9.0),
        (5.0, 6.0, 6.5, 7.0),
        (8.0, 7.5, 8.0, 8.5),
    ]
    for i, ((name, *_), s) in enumerate(zip(STUDENTS, scores, strict=False), start=1):
        ws.append([i, name, *s])
    _save(wb, path)


def make_three_level_header(path: Path) -> None:
    """Tên bảng gộp ngang nằm sát trên bảng + tiêu đề 3 tầng.

    Học kỳ > Lý thuyết/Thực hành > Giữa kỳ/Cuối kỳ; STT, Họ và tên, Xếp loại gộp dọc 3 tầng.
    """
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Điểm chi tiết"
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["A1"] = "BẢNG ĐIỂM CHI TIẾT NĂM HỌC 2025-2026"
    ws.merge_cells("A1:K1")
    ws["A1"].font = Font(bold=True)
    ws["A1"].alignment = center
    for col, label in (("A", "STT"), ("B", "Họ và tên"), ("K", "Xếp loại")):
        ws[f"{col}2"] = label
        ws.merge_cells(f"{col}2:{col}4")
    ws["C2"] = "Học kỳ 1"
    ws.merge_cells("C2:F2")
    ws["G2"] = "Học kỳ 2"
    ws.merge_cells("G2:J2")
    for start in (3, 7):  # cột C và G
        for k, part in enumerate(("Lý thuyết", "Thực hành")):
            c1 = start + 2 * k
            ws.cell(row=3, column=c1, value=part)
            ws.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c1 + 1)
            ws.cell(row=4, column=c1, value="Giữa kỳ")
            ws.cell(row=4, column=c1 + 1, value="Cuối kỳ")
    for row in ws.iter_rows(min_row=2, max_row=4, min_col=1, max_col=11):
        for c in row:
            c.font = Font(bold=True)
            c.alignment = center
    scores = [
        (7.0, 8.0, 8.5, 9.0, 7.5, 8.5, 9.0, 8.0, "Giỏi"),
        (6.5, 7.0, 7.5, 7.0, 8.0, 7.5, 7.0, 7.5, "Khá"),
        (9.0, 8.5, 9.5, 9.0, 9.5, 9.0, 9.0, 9.5, "Xuất sắc"),
        (5.0, 6.0, 6.5, 6.0, 6.5, 7.0, 6.0, 6.5, "Trung bình"),
        (8.0, 7.5, 8.0, 8.5, 8.0, 8.5, 8.5, 8.0, "Giỏi"),
        (7.5, 7.0, 6.5, 7.5, 7.0, 7.5, 8.0, 7.0, "Khá"),
    ]
    for i, ((name, *_), s) in enumerate(zip(STUDENTS, scores, strict=False), start=1):
        ws.append([i, name, *s])
    _save(wb, path)


def make_merged_rows(path: Path) -> None:
    """Cột Khoa gộp dọc qua nhiều dòng."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Tuyển sinh"
    ws.append(["Khoa", "Ngành", "Chỉ tiêu", "Số trúng tuyển"])
    _bold_row(ws, 1, 1, 4)
    data = [
        (
            "Công nghệ thông tin",
            [
                ("Khoa học máy tính", 120, 118),
                ("Hệ thống thông tin", 80, 75),
                ("Kỹ thuật phần mềm", 100, 102),
            ],
        ),
        (
            "Điện tử viễn thông",
            [("Kỹ thuật điện tử", 90, 85), ("Kỹ thuật viễn thông", 60, 58)],
        ),
        (
            "Cơ học kỹ thuật",
            [
                ("Cơ kỹ thuật", 50, 47),
                ("Kỹ thuật robot", 70, 71),
                ("Kỹ thuật hàng không", 40, 40),
                ("Công nghệ hàng không vũ trụ", 30, 28),
            ],
        ),
    ]
    row = 2
    for faculty, majors in data:
        first = row
        for major, quota, admitted in majors:
            ws.cell(row=row, column=2, value=major)
            ws.cell(row=row, column=3, value=quota)
            ws.cell(row=row, column=4, value=admitted)
            row += 1
        ws.cell(row=first, column=1, value=faculty).alignment = Alignment(
            vertical="center"
        )
        if row - 1 > first:
            ws.merge_cells(
                start_row=first, start_column=1, end_row=row - 1, end_column=1
            )
    _save(wb, path)


def make_multi_table(path: Path) -> None:
    """Hai bảng trong một sheet, cách nhau một dòng trống."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Tổng hợp"
    # Bảng 1: dòng 1-5
    ws.append(["Tháng", "Doanh thu", "Chi phí"])
    _bold_row(ws, 1, 1, 3)
    for r in [
        ("Tháng 1", 120000000, 85000000),
        ("Tháng 2", 98000000, 70000000),
        ("Tháng 3", 135000000, 90000000),
        ("Tháng 4", 110000000, 76000000),
    ]:
        ws.append(list(r))
    # Dòng 6 để trống
    ws.append([])
    # Bảng 2: dòng 7-10
    ws.append(["Chi nhánh", "Người phụ trách", "Số nhân viên"])
    _bold_row(ws, 7, 1, 3)
    for r in [
        ("Hà Nội", "Nguyễn Văn Hùng", 25),
        ("Đà Nẵng", "Trần Thị Mai", 12),
        ("TP. Hồ Chí Minh", "Lê Quang Vinh", 31),
    ]:
        ws.append(list(r))
    _save(wb, path)


def make_admin_form(path: Path) -> None:
    """Biểu mẫu hành chính: quốc hiệu, tên báo cáo, bảng, phần chữ ký."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Báo cáo"
    center = Alignment(horizontal="center", vertical="center")
    ws["A1"] = "TRƯỜNG ĐẠI HỌC CÔNG NGHỆ"
    ws["D1"] = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
    ws["A2"] = "PHÒNG HÀNH CHÍNH - QUẢN TRỊ"
    ws["D2"] = "Độc lập - Tự do - Hạnh phúc"
    ws.merge_cells("A1:C1")
    ws.merge_cells("D1:F1")
    ws.merge_cells("A2:C2")
    ws.merge_cells("D2:F2")
    ws["A4"] = "BÁO CÁO CHI TIÊU VĂN PHÒNG PHẨM QUÝ III NĂM 2026"
    ws.merge_cells("A4:F4")
    ws["A5"] = "(Kèm theo Công văn số 125/CV-HCQT ngày 15/10/2026)"
    ws.merge_cells("A5:F5")
    for ref in ("A1", "D1", "A2", "D2", "A4", "A5"):
        ws[ref].alignment = center
    for ref in ("A1", "D1", "D2", "A4"):
        ws[ref].font = Font(bold=True)

    header = ["STT", "Nội dung chi", "Đơn vị tính", "Số lượng", "Đơn giá", "Thành tiền"]
    header_row = 7
    for j, h in enumerate(header, start=1):
        ws.cell(row=header_row, column=j, value=h).font = Font(bold=True)
    for i, (_, name, unit, qty, price) in enumerate(PRODUCTS, start=1):
        r = header_row + i
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=unit)
        ws.cell(row=r, column=4, value=qty)
        ws.cell(row=r, column=5, value=price).number_format = "#,##0"
        ws.cell(row=r, column=6, value=f"=D{r}*E{r}").number_format = "#,##0"
    last = header_row + len(PRODUCTS)

    sign_row = last + 3
    ws.cell(row=sign_row, column=4, value="Hà Nội, ngày 29 tháng 11 năm 2026")
    ws.merge_cells(start_row=sign_row, start_column=4, end_row=sign_row, end_column=6)
    ws.cell(row=sign_row + 1, column=1, value="Người lập biểu").font = Font(bold=True)
    ws.cell(row=sign_row + 1, column=4, value="Trưởng phòng").font = Font(bold=True)
    ws.cell(row=sign_row + 2, column=1, value="(Ký, ghi rõ họ tên)")
    ws.cell(row=sign_row + 2, column=4, value="(Ký, đóng dấu)")
    ws.cell(row=sign_row + 6, column=1, value="Nguyễn Thị Hoa")
    ws.cell(row=sign_row + 6, column=4, value="Trần Văn Khánh")
    _save(wb, path)


def make_totals(path: Path) -> None:
    """Bảng có dòng Tổng cộng dùng công thức SUM."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Lương tháng 11"
    ws.append(["STT", "Họ và tên", "Lương cơ bản", "Phụ cấp", "Thực lĩnh"])
    _bold_row(ws, 1, 1, 5)
    staff = [
        ("Nguyễn Thị Lan", 12500000, 1500000),
        ("Trần Văn Minh", 15000000, 2000000),
        ("Lê Thị Ngọc", 11000000, 1200000),
        ("Phạm Văn Ôn", 16500000, 2500000),
    ]
    for i, (name, base, allowance) in enumerate(staff, start=1):
        r = i + 1
        ws.append([i, name, base, allowance, f"=C{r}+D{r}"])
    last = len(staff) + 1
    total_row = last + 1
    ws.cell(row=total_row, column=1, value="Tổng cộng")
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=2)
    for col_letter, col in (("C", 3), ("D", 4), ("E", 5)):
        ws.cell(
            row=total_row, column=col, value=f"=SUM({col_letter}2:{col_letter}{last})"
        )
    _bold_row(ws, total_row, 1, 5)
    for row in ws.iter_rows(min_row=2, max_row=total_row, min_col=3, max_col=5):
        for c in row:
            c.number_format = "#,##0"
    _save(wb, path)


def make_vn_formats(path: Path) -> None:
    """Số, ngày, phần trăm kiểu Việt Nam: vừa dạng chuỗi, vừa dạng giá trị thật có định dạng."""
    wb = _new_workbook()
    ws = wb.active
    ws.title = "Định dạng"
    ws.append(
        [
            "Khoản mục",
            "Số tiền (chuỗi)",
            "Ngày (chuỗi)",
            "Tỉ lệ (chuỗi)",
            "Số tiền (số)",
            "Ngày (ngày)",
            "Tỉ lệ (số)",
        ]
    )
    _bold_row(ws, 1, 1, 7)
    rows = [
        (
            "Học phí",
            "1.000.000",
            "29/11/2026",
            "12,5%",
            1000000,
            date(2026, 11, 29),
            0.125,
        ),
        ("Ký túc xá", "450.000", "01/12/2026", "5%", 450000, date(2026, 12, 1), 0.05),
        (
            "Bảo hiểm y tế",
            "1.105.650",
            "15/01/2027",
            "4,5%",
            1105650,
            date(2027, 1, 15),
            0.045,
        ),
        ("Giáo trình", "325.500", "03/02/2027", "100%", 325500, date(2027, 2, 3), 1.0),
        (
            "Phí thi lại",
            "2.500.000,75",
            "28/02/2027",
            "0,25%",
            2500000.75,
            date(2027, 2, 28),
            0.0025,
        ),
    ]
    for i, r in enumerate(rows, start=2):
        ws.append(list(r))
        ws.cell(row=i, column=5).number_format = "#,##0.00"
        ws.cell(row=i, column=6).number_format = "dd/mm/yyyy"
        ws.cell(row=i, column=7).number_format = "0.00%"
    _save(wb, path)


def make_multi_sheet(path: Path) -> None:
    """3 sheet, trong đó sheet thứ 3 bị ẩn."""
    wb = _new_workbook()
    ws1 = wb.active
    ws1.title = "Lớp CNTT1"
    ws1.append(["STT", "Họ và tên", "Điểm TB"])
    for i, (name, _, cls, score) in enumerate(STUDENTS, start=1):
        if cls == "K68-CNTT1":
            ws1.append([i, name, score])

    ws2 = wb.create_sheet("Lớp CNTT2")
    ws2.append(["STT", "Họ và tên", "Điểm TB"])
    for i, (name, _, cls, score) in enumerate(STUDENTS, start=1):
        if cls == "K68-CNTT2":
            ws2.append([i, name, score])

    ws3 = wb.create_sheet("Ghi chú nội bộ")
    ws3.append(["Mục", "Nội dung"])
    ws3.append(["Người cập nhật", "Cô Nguyễn Thị Thu"])
    ws3.append(["Lưu ý", "Không gửi sheet này cho sinh viên"])
    ws3.sheet_state = "hidden"
    _save(wb, path)


def _csv_text(delimiter: str) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=delimiter, lineterminator="\r\n")
    writer.writerow(["Mã hàng", "Tên hàng", "Đơn vị tính", "Số lượng", "Đơn giá"])
    for row in PRODUCTS:
        writer.writerow(row)
    return buf.getvalue()


def make_csv_utf8_bom(path: Path) -> None:
    """CSV UTF-8 có BOM, phân cách bằng dấu phẩy (kiểu Excel 'CSV UTF-8')."""
    path.write_bytes(_csv_text(",").encode("utf-8-sig"))


# Dấu thanh tiếng Việt (tổ hợp); cp1258 mã hóa riêng các dấu này
_TONE_MARKS = {"̀", "́", "̃", "̉", "̣"}


def to_cp1258(text: str) -> bytes:
    """Mã hóa sang Windows-1258.

    cp1258 chỉ có sẵn một số ký tự dựng sẵn; ký tự nào không có thì tách thành
    chữ cơ sở (giữ mũ/trăng/móc) + dấu thanh tổ hợp.
    """
    out = bytearray()
    for ch in text:
        try:
            out += ch.encode("cp1258")
            continue
        except UnicodeEncodeError:
            pass
        decomposed = unicodedata.normalize("NFD", ch)
        base = "".join(c for c in decomposed if c not in _TONE_MARKS)
        tones = "".join(c for c in decomposed if c in _TONE_MARKS)
        out += unicodedata.normalize("NFC", base).encode("cp1258")
        out += tones.encode("cp1258")
    return bytes(out)


def make_csv_cp1258(path: Path) -> None:
    """CSV mã Windows-1258, phân cách bằng dấu chấm phẩy (kiểu Excel cũ, vùng VN)."""
    path.write_bytes(to_cp1258(_csv_text(";")))


FIXTURES: dict[str, Callable[[Path], None]] = {
    "simple.xlsx": make_simple,
    "offset.xlsx": make_offset,
    "merged_header.xlsx": make_merged_header,
    "merged_rows.xlsx": make_merged_rows,
    "three_level_header.xlsx": make_three_level_header,
    "multi_table.xlsx": make_multi_table,
    "admin_form.xlsx": make_admin_form,
    "totals.xlsx": make_totals,
    "vn_formats.xlsx": make_vn_formats,
    "multi_sheet.xlsx": make_multi_sheet,
    "vn_utf8_bom.csv": make_csv_utf8_bom,
    "vn_cp1258.csv": make_csv_cp1258,
}


def generate_all(out_dir: Path = OUT_DIR) -> list[Path]:
    """Sinh toàn bộ file mẫu vào out_dir, trả về danh sách đường dẫn."""
    out_dir.mkdir(parents=True, exist_ok=True)
    paths: list[Path] = []
    for name, maker in FIXTURES.items():
        path = out_dir / name
        maker(path)
        paths.append(path)
        logger.info("Đã sinh %s", path.name)
    return paths


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(message)s", stream=sys.stderr)
    generated = generate_all()
    logger.info("Hoàn tất: %d file trong %s", len(generated), OUT_DIR)
