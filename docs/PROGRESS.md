# Tiến độ ExcelMind

Cập nhật lần cuối: 2026-11-30

## Các phân đoạn
- [x] P0 Khởi tạo dự án
- [x] P1 Đọc file Excel
- [x] P2 Phát hiện vùng bảng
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
| 2026-11-29 | P0 | Script file mẫu tự đặt độ rộng cột theo nội dung (bỏ qua ô gộp ngang); `.gitattributes` giữ nguyên byte CSV mẫu (`-text`). | Mở bằng Excel không hiện `########`; git (autocrlf=true) không đổi CRLF của CSV. |
| 2026-11-29 | P0 | Dùng cấu hình mặc định của ruff (chưa thêm [tool.ruff]); code đã chạy `ruff format`. | Đơn giản; thêm luật khi cần. |
| 2026-11-29 | P1 | `Sheet.cells` là dict `(dòng, cột) -> Cell`, chỉ chứa ô có dữ liệu (khác None, không phải chuỗi toàn khoảng trắng); `n_rows`/`n_cols` là dòng/cột CUỐI có dữ liệu (không phải số dòng của vùng), có `min_row`/`min_col`/`used_range` để biết điểm bắt đầu. | Giữ nguyên tọa độ Excel để dẫn nguồn; bảng thưa không tốn bộ nhớ; tra ô O(1) cho P2/P3. |
| 2026-11-29 | P1 | xlsx: duyệt `ws._cells` (thuộc tính nội bộ của openpyxl) thay cho `iter_rows`/`max_row`. Vùng gộp có ô trên-trái chứa dữ liệu được tính vào `n_rows`/`n_cols`. | `_cells` chỉ chứa ô có trong XML nên không bị phình do định dạng; phải kiểm tra lại khi nâng cấp openpyxl. Không dùng read_only vì chế độ này không có ô gộp. |
| 2026-11-29 | P1 | Mở xlsx 2 lần; ô có công thức mà giá trị cache là None thì `value=None`, `value_missing=True`, `data_type="unknown"`, và thêm MỘT cảnh báo cho mỗi sheet (số ô + tối đa 5 địa chỉ) vào `Workbook.warnings`. Thêm trường `Workbook.warnings`. | Cảnh báo gom theo sheet để không làm ngập front matter; warnings sẽ đưa thẳng vào Markdown ở P5. |
| 2026-11-29 | P1 | CSV: thử UTF-8 BOM -> UTF-8 strict -> charset-normalizer -> cp1258 (thay ký tự lỗi + cảnh báo), sau đó chuẩn hóa NFC. Dấu phân cách: thử `,` `;` tab, chọn dấu có điểm (tỉ lệ dòng có số cột bằng mode, mode) cao nhất trên 50 dòng đầu. Mọi giá trị CSV giữ nguyên chuỗi. | UTF-8 strict giải mã được thì gần như chắc chắn đúng, tránh charset-normalizer đoán nhầm file ngắn; chuẩn hóa số/ngày để P4 làm. |
| 2026-11-29 | P1 | Chọn reader theo đuôi (.xlsx, .xlsm, .xls, .csv) nhưng kiểm tra chữ ký đầu file để báo lỗi rõ: xlsx có mật khẩu (file OLE chứa stream `EncryptionInfo`/`EncryptedPackage`), .xls đặt đuôi .xlsx và ngược lại, file hỏng, file rỗng, file khóa tạm `~$` của Excel, file bị khóa/không có quyền. Mọi lỗi là `ReaderError` tiếng Việt, traceback chỉ ghi vào log debug. | Đúng quy ước "không để lộ traceback"; không cần thêm thư viện (msoffcrypto/olefile). |
| 2026-11-29 | P1 | .xls: số nguyên (xlrd luôn trả float) đổi về int; định dạng số lấy qua `xf_list`/`format_map`; `formula` luôn None và thêm cảnh báo "không đọc được công thức". | Giống kết quả openpyxl để các bước sau không phân biệt nguồn. |
| 2026-11-29 | P1 | Lệnh debug `uv run python -m excel2md.reader <file> [--cells N] [-v]` in ra stdout; log chỉ hiện với `-v`. | Đây là công cụ debug, không thuộc lõi nên được phép in stdout. |
| 2026-11-30 | P2 | Ma trận bool `n_rows x n_cols`; vùng gộp chỉ được tô kín khi ô trên-trái có dữ liệu, vùng gộp rỗng bị bỏ qua. | Ô gộp tiêu đề không bị cắt rời; vùng gộp chỉ để định dạng không sinh vùng ảo. |
| 2026-11-30 | P2 | `min_blank_rows=k`: trước khi `ndimage.label` (8 hướng), kéo dài mỗi ô xuống k-1 dòng để lấp khoảng trống ngắn; bbox tính trên ô gốc. Chỉ áp dụng cho dòng; cột trống luôn tách vùng (1 cột trống là đủ). | `ndimage.label` chỉ nhận structure 3x3 nên không nới khoảng cách trực tiếp được. |
| 2026-11-30 | P2 | Gộp bbox chồng lấn bằng vòng lặp đến khi ổn định (O(n²) mỗi vòng). | Số vùng mỗi sheet nhỏ; xử lý được chuỗi A chồng B, (A+B) chồng C. |
| 2026-11-30 | P2 | Phân loại (`classify.py`, luật theo thứ tự): (1) ô thật chỉ trên 1 dòng hoặc 1 cột và toàn chữ → DESCRIPTION; (2) mọi ô là trên-trái của ô gộp ngang ≥3 cột → DESCRIPTION; (3) có từ khóa hành chính và ≤6 dòng → DESCRIPTION; (4) ≥2 dòng, ≥2 cột và ≥50% cột (có ≥2 giá trị dưới dòng đầu) có kiểu nhất quán ≥60% → TABLE; (5) toàn chữ, mật độ <0.5 → DESCRIPTION; còn lại TABLE. | Ưu tiên không bỏ sót bảng: mơ hồ thì coi là bảng. Giới hạn số dòng cho luật từ khóa để bảng có ô "Người lập" không bị nhận nhầm. |
| 2026-11-30 | P2 | API: `detect_regions(sheet, min_blank_rows=1) -> list[Region]` sắp theo (min_row, min_col); `detect_workbook(wb) -> dict[tên sheet, list[Region]]` giữ thứ tự sheet. Sheet ẩn vẫn được phát hiện vùng. | Bước sau (P3, P5) tự quyết định bỏ sheet ẩn hay không. |
| 2026-11-30 | P2 | Lệnh debug `uv run python -m excel2md.detect <file> [--min-blank-rows N] [-v]` in loại vùng + địa chỉ A1 + 80 ký tự đầu của chữ mô tả. | Kiểm tra nhanh trên file thật. |

## Lỗi và hạn chế còn tồn
- `src/excel2md/__init__.py` vẫn là `main()` mẫu của uv (in "Hello from excel2md!"), được gọi qua entry point `excel2md = "excel2md:main"`. Đến P5 cần thay bằng `cli.py` (Typer) và sửa `[project.scripts]` bằng lệnh hoặc báo trước khi sửa tay.
- Các file .xlsx do openpyxl sinh KHÔNG có giá trị cache cho ô công thức (totals.xlsx 7 ô, admin_form.xlsx cột Thành tiền 6 ô). P1 đã đánh dấu `value_missing=True` và cảnh báo, nhưng CHƯA tự tính lại giá trị. Đường "có cache" chỉ được test bằng file giả lập (chèn `<v>` vào XML).
- Chưa có file .xls mẫu (openpyxl không ghi được .xls); fixtures/real/ đang trống. `test_xls_files_readable` đang bị skip. `xls_reader` mới được thử tay bằng file tạo bằng xlwt (chạy tạm qua `uv run --with xlwt`, không thêm vào dependencies): ô gộp, sheet ẩn, ngày, định dạng đều đúng.
- .xls: xlrd 2.x không đọc được công thức. Ô công thức không có giá trị cache (file do xlwt sinh) bị bỏ qua hoàn toàn; file lưu bằng Excel thì luôn có cache nên không ảnh hưởng.
- `xlsx_reader` dựa vào `Worksheet._cells` (API nội bộ openpyxl 3.1.5). Nâng cấp openpyxl thì chạy lại test_reader.
- Phát hiện mật khẩu dựa vào tên stream trong file OLE, chưa thử với file có mật khẩu thật (test dùng file giả lập). File .xls có mật khẩu dựa vào thông báo "encrypted" của xlrd.
- Chưa hỗ trợ: .ods, .xlsb, chartsheet (bỏ qua và cảnh báo), ô có rich text (openpyxl trả chuỗi thường nên mất định dạng chữ, không ảnh hưởng nội dung), comment, hyperlink, bảng Excel (ListObject) và named range.
- CSV: chưa đoán dấu `|` và chưa xử lý file chứa nhiều bảng hay dòng tiêu đề lệch số cột (dòng lệch vẫn được đọc nguyên, đoán dấu phân cách theo mode).
- Mở vn_cp1258.csv trực tiếp bằng Excel (máy ANSI 1252, phân cách mặc định `,`) sẽ bị lỗi font và dồn vào 1 cột. Đây là đúng tình huống thực tế cần mô phỏng, KHÔNG phải lỗi của file mẫu.
- Node vừa cài nên terminal/VS Code đang mở chưa nhận PATH mới: cần mở lại VS Code trước khi dùng `node`/`npm`.
- P2: tiêu đề bảng nằm SÁT trên bảng (không có dòng trống) sẽ bị gộp chung vào vùng TABLE; P3 cần tách dòng tiêu đề gộp rộng ở đầu bảng ra. Ngược lại, khối chữ ký bị tách thành nhiều vùng nhỏ (admin_form: D16:F18, A17:A18, A22, D22) vì cách nhau cột/dòng trống; chưa gom thành một khối "chữ ký".
- P2: hai bảng đặt sát nhau (không có dòng/cột trống) hoặc nối nhau qua một ô chéo sẽ bị gộp thành một vùng. Ghi chú/ô lẻ đặt sát góc bảng cũng làm phình bbox.
- P2: heuristic mới chỉ kiểm trên file mẫu tự sinh; ngưỡng (`WIDE_MERGE_MIN_COLS=3`, `KEYWORD_MAX_ROWS=6`, `COLUMN_TYPE_CONSISTENCY=0.6`, `SPARSE_TEXT_DENSITY=0.5`) cần chỉnh lại khi có file thật. Ô công thức thiếu cache có `data_type="unknown"` nên làm giảm điểm "nhất quán" của cột (admin_form cột F vẫn qua vì các cột khác đủ). Một dòng/cột toàn số đứng riêng được coi là TABLE.
- P2: ma trận dựng từ A1 đến ô cuối nên sheet có ô lẻ ở rất xa (ví dụ XFD1048576) sẽ tốn bộ nhớ lớn (bool 1 byte/ô); chưa cắt theo min_row/min_col hay dùng ma trận thưa.

## File thật bị xử lý sai (để phân tích lỗi trong báo cáo)
| File | Phân đoạn | Hiện tượng | Nguyên nhân | Đã sửa? |
|---|---|---|---|---|

## Ghi chú cho phiên sau
- Dùng reader: `from excel2md.reader import read_workbook, ReaderError`; `sheet.get(r, c)` trả Cell hoặc None; `sheet.cells` đã sắp theo dòng rồi cột.
- P2 (phát hiện vùng bảng):
  - Dựng lưới bool từ `sheet.cells` (kích thước `n_rows x n_cols`), nhớ tô cả vùng trong `merged_ranges` là "có dữ liệu" để ô gộp không bị cắt rời (A4:F4 trong admin_form.xlsx chỉ có giá trị ở A4).
  - Bắt đầu vùng không phải lúc nào cũng là A1: dùng `min_row`/`min_col` (offset.xlsx là C5:F10).
  - Ô `value_missing=True` vẫn là ô có dữ liệu (có công thức) dù `value=None`: khi kiểm tra "ô trống" phải xét cả `formula`.
- Dùng detect: `from excel2md.detect import detect_regions, detect_workbook, Region, RegionKind`; `region.ref` cho địa chỉ A1. Chỉnh heuristic ở hằng số đầu `detect/classify.py`, hàm `classify_region()`.
- P3 (ô gộp, tiêu đề nhiều tầng): chỉ xử lý vùng `kind == TABLE`; vùng TABLE có thể chứa ô gộp chỉ thò một phần vào bbox (vì bbox lấy theo ô gộp có dữ liệu) và có thể chứa dòng tiêu đề gộp rộng ở đầu (xem hạn chế P2). merged_header.xlsx là A1:F7 (tiêu đề 2 tầng ở dòng 1-2), merged_rows.xlsx là A1:D10 (gộp dọc cột A), totals.xlsx dòng tổng A6:B6 nằm trong vùng bảng.
- P5: vùng DESCRIPTION đã có `text` sẵn để in "> Thông tin mô tả: ...".
- P4 (làm sạch): giá trị CSV toàn là chuỗi ("1.000.000", "12,5%"); xlsx có số thật kèm `number_format`. Ngày đọc ra `datetime`.
- P5: đưa `Workbook.warnings` vào front matter; cân nhắc tự tính công thức đơn giản (SUM, phép + * giữa ô) khi `value_missing`.
- Cần một file .xls thật (lưu từ Excel/LibreOffice) bỏ vào fixtures/real/ để bỏ skip test xls. Có thể cân nhắc thêm xlwt vào nhóm dev để generate_fixtures.py sinh .xls (phải báo trước vì sửa code P0).
- Thêm file mẫu mới: sửa generate_fixtures.py (thêm vào dict FIXTURES), chạy lại script, cập nhật danh sách trong tests/test_fixtures.py.
- Ghi nhớ đặc điểm từng file mẫu: offset.xlsx bắt đầu từ C5; multi_table.xlsx có bảng 1 ở A1:C5, dòng 6 trống, bảng 2 ở A7:C10; admin_form.xlsx có bảng ở A7:F13, chữ ký từ dòng 16; totals.xlsx có dòng tổng ở dòng 6 (A6:B6 gộp).

## Nhật ký (mới nhất ở trên)
- 2026-11-30 — Xong P2: module detect (ma trận numpy + ndimage.label 8 hướng, gộp bbox, heuristic TABLE/DESCRIPTION, lệnh debug `python -m excel2md.detect`), 40 test mới; tổng 119 qua, 1 skip, ruff sạch.
- 2026-11-29 — Xong P1: module reader (xlsx/xls/csv, ReaderError tiếng Việt, lệnh debug `python -m excel2md.reader`), 57 test mới (+1 skip); tổng 79 qua, 1 skip (chưa có .xls), ruff sạch.
- 2026-11-29 — Xong P0: cài môi trường, khởi tạo core/ (uv, excel2md), khung thư mục, 11 file mẫu và test (22 test qua, ruff sạch).
- 2026-11-29 — Tạo file tiến độ.
