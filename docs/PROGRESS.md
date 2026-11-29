# Tiến độ ExcelMind

Cập nhật lần cuối: 2026-11-29

## Các phân đoạn
- [x] P0 Khởi tạo dự án
- [ ] P1 Đọc file Excel
- [ ] P2 Phát hiện vùng bảng
- [ ] P3 Ô gộp và tiêu đề nhiều tầng
- [ ] P4 Làm sạch và chuẩn hóa
- [ ] P5 Xuất Markdown và CLI
- [ ] P6 Hỏi đáp AI qua dòng lệnh
- [ ] P7a Bộ dữ liệu đánh giá
- [ ] P7b Chạy đánh giá và phân tích kết quả
- [ ] P8 Máy chủ JSON-RPC
- [ ] P9 Khung VS Code Extension
- [ ] P10 Theo dõi file và cập nhật từng phần
- [ ] P11a Webview xem trước
- [ ] P11b Khung chat
- [ ] P12 Hoàn thiện và đóng gói

## Đang làm
(chưa có)

## Quyết định kỹ thuật
| Ngày | Phân đoạn | Quyết định | Lý do |
|---|---|---|---|
| 2026-11-29 | P0 | Môi trường: uv 0.11.3, Python 3.12.13 (cài qua uv), Node.js 26.13.1 LTS (winget), npm 11.20.0. | Cố định phiên bản để mọi máy chạy giống nhau, không phụ thuộc Python hệ thống. |
| 2026-11-29 | P0 | Gói lõi tạo bằng `uv init --package`, bố cục src/excel2md/, build backend uv_build; thư viện cài bằng `uv add` (khóa trong uv.lock). | Theo quy ước dự án; uv.lock được commit để tái lập môi trường. |
| 2026-11-29 | P0 | File mẫu do generate_fixtures.py sinh và được commit vào git; script ghi cố định thời gian (dcterms:modified và header zip) nên chạy lại cho file giống hệt. | Test chạy được ngay sau khi clone; sinh lại không gây diff giả. |
| 2026-11-29 | P0 | vn_utf8_bom.csv phân cách bằng `,`; vn_cp1258.csv phân cách bằng `;` và lưu dấu thanh dạng tổ hợp (chuẩn Windows-1258). | Mô phỏng hai kiểu CSV hay gặp ở VN (Excel "CSV UTF-8" và Excel cũ vùng VN), để P1 phải đoán cả mã hóa lẫn dấu phân cách. |
| 2026-11-29 | P0 | Dùng cấu hình mặc định của ruff (chưa thêm [tool.ruff]); code đã chạy `ruff format`. | Đơn giản; thêm luật khi cần. |

## Lỗi và hạn chế còn tồn
- `src/excel2md/__init__.py` vẫn là `main()` mẫu của uv (in "Hello from excel2md!"), được gọi qua entry point `excel2md = "excel2md:main"`. Đến P5 cần thay bằng `cli.py` (Typer) và sửa `[project.scripts]` bằng lệnh hoặc báo trước khi sửa tay.
- Các file .xlsx do openpyxl sinh KHÔNG có giá trị cache cho ô công thức (totals.xlsx, admin_form.xlsx cột Thành tiền). Đọc bằng `data_only=True` sẽ ra None, cần xử lý qua `Cell.value_missing` hoặc tự tính.
- Chưa có file .xls mẫu (openpyxl không ghi được .xls); fixtures/real/ đang trống.
- Node vừa cài nên terminal/VS Code đang mở chưa nhận PATH mới: cần mở lại VS Code trước khi dùng `node`/`npm`.

## File thật bị xử lý sai (để phân tích lỗi trong báo cáo)
| File | Phân đoạn | Hiện tượng | Nguyên nhân | Đã sửa? |
|---|---|---|---|---|

## Ghi chú cho phiên sau
- P1 (đọc file):
  - CSV: dùng charset-normalizer để đoán mã hóa, rồi chuẩn hóa chuỗi về Unicode NFC (cp1258 giải mã ra dạng tổ hợp, so sánh trực tiếp với chuỗi NFC sẽ sai). Cần đoán dấu phân cách (`,` hoặc `;`).
  - Mở xlsx hai lần (công thức và `data_only=True`) để có cả `formula` lẫn `value`; ô công thức không có cache thì đặt `value_missing=True`.
  - Giữ `sheet_state` (multi_sheet.xlsx có 1 sheet ẩn) và `merged_cells.ranges`.
  - Cần một file .xls thật (lưu từ Excel/LibreOffice) bỏ vào fixtures/ hoặc fixtures/real/ để test xlrd.
- Thêm file mẫu mới: sửa generate_fixtures.py (thêm vào dict FIXTURES), chạy lại script, cập nhật danh sách trong tests/test_fixtures.py.
- Ghi nhớ đặc điểm từng file mẫu: offset.xlsx bắt đầu từ C5; multi_table.xlsx có bảng 1 ở A1:C5, dòng 6 trống, bảng 2 ở A7:C10; admin_form.xlsx có bảng ở A7:F13, chữ ký từ dòng 16; totals.xlsx có dòng tổng ở dòng 6 (A6:B6 gộp).

## Nhật ký (mới nhất ở trên)
- 2026-11-29 — Xong P0: cài môi trường, khởi tạo core/ (uv, excel2md), khung thư mục, 11 file mẫu và test (22 test qua, ruff sạch).
- 2026-11-29 — Tạo file tiến độ.
