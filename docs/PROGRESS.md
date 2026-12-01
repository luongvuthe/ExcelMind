# Tiến độ ExcelMind

Cập nhật lần cuối: 2026-12-01

## Các phân đoạn
- [x] P0 Khởi tạo dự án
- [x] P1 Đọc file Excel
- [x] P2 Phát hiện vùng bảng
- [x] P3 Ô gộp và tiêu đề nhiều tầng
- [x] P4 Làm sạch và chuẩn hóa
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
| 2026-11-30 | P3 | Tách **tên bảng** nằm sát trên bảng (P2 gộp chung vào vùng TABLE) trước khi đếm tầng tiêu đề: tối đa 2 dòng đầu, dòng chỉ có đúng 1 ô chữ, ô đó gộp ngang 1 dòng phủ ≥80% chiều rộng vùng, hoặc không gộp nhưng vùng rộng ≥3 cột; luôn chừa ≥2 dòng. Lưu vào `FlatTable.title` (nhiều dòng nối `\n`) và `title_rows`. | Nếu coi là tầng tiêu đề, mọi cột bị thêm tiền tố vô ích ("DANH SÁCH… - STT"). Ô phủ gần hết chiều rộng không phân biệt được cột nên tách ra không mất thông tin, và P5 có thể in tên bảng. Làm ở P3 để không sửa code P2 và giữ tên gắn với đúng bảng. |
| 2026-11-30 | P3 | Số tầng tiêu đề: dòng đầu (sau tên bảng) luôn là tiêu đề; dòng tiếp theo là tiêu đề nếu nằm trong ô gộp dọc bắt đầu ở tầng trên, hoặc (≥60% ô là chữ hoặc có ô gộp ngang) VÀ kiểu không khớp kiểu phổ biến của từng cột ở ≤20 dòng bên dưới (khớp ≥80% số cột thì là dữ liệu). Tối đa 4 tầng, luôn chừa ≥1 dòng dữ liệu. Ngưỡng ở đầu `transform/headers.py`. | Đúng mô tả phân đoạn; luật ô gộp dọc bắt buộc giúp tiêu đề kiểu "STT gộp A2:A4" không bị cắt giữa chừng. |
| 2026-11-30 | P3 | Làm phẳng tiêu đề: đọc giá trị theo ô gốc của vùng gộp (ô gộp ngang lặp cho mọi cột con), nối tầng bằng `" - "`, bỏ tầng liền nhau trùng chữ (gộp dọc hoặc viết lặp), gom khoảng trắng/xuống dòng trong ô tiêu đề thành 1 dấu cách, số nguyên dạng float in không có ".0", ngày in dd/mm/yyyy. Cột không tên → `Cột_<chữ cái Excel>`; trùng tên → `_2`, `_3` (bỏ qua hậu tố đã có). | Tên cột ngắn gọn, ổn định để AI tham chiếu. |
| 2026-11-30 | P3 | Phần dữ liệu: ô gộp dọc điền xuống; ô gộp ngang (và gộp khối) giữ giá trị ở cột đầu NẰM TRONG vùng, cột còn lại `None`, ghi vùng gộp gốc vào `data_merges` (gộp khối vẫn điền xuống ở cột đầu). Bỏ dòng không có ô nào của chính nó (dòng trống), `source_rows` giữ số dòng Excel gốc. `rows` là giá trị thô, chưa chuẩn hóa. | P4 lo chuẩn hóa; giữ tọa độ gốc để dẫn nguồn và tra lại `Cell` (number_format) khi cần. |
| 2026-11-30 | P3 | `MergeMap` chỉ dựng bảng tra cho phần vùng gộp giao với Region (cắt theo bbox), bỏ "gộp" 1 ô. Thêm `transform/flatten.py` (nối các bước) và lệnh debug `uv run python -m excel2md.transform <file> [--rows N] [--min-blank-rows N] [-v]`. | Tránh tốn bộ nhớ với vùng gộp cả cột; cùng kiểu lệnh debug của P1/P2. |
| 2026-11-30 | P3 | Thêm file mẫu `three_level_header.xlsx` (tên bảng gộp A1:K1 sát trên bảng; tiêu đề 3 tầng Học kỳ > Lý thuyết/Thực hành > Giữa kỳ/Cuối kỳ; STT/Họ và tên/Xếp loại gộp dọc A2:A4…). Sửa code P0 (đã báo trước): `generate_fixtures.py` và danh sách trong `test_fixtures.py`. | Một file kiểm cả tách tên bảng lẫn 3 tầng tiêu đề; các file mẫu cũ sinh lại giống hệt byte. |
| 2026-12-01 | P4 | API `clean_table(flat, sheet=None) -> CleanTable` (và `clean_tables`). `sheet` dùng để lấy `number_format` (qua `MergeMap.cell_at`, ô gộp lấy ô gốc) và công thức (chỉ của chính ô). Không có sheet thì chỉ suy theo giá trị. `CleanTable` giữ tham chiếu `flat` thay vì kế thừa. | Test được bằng FlatTable giả; P5 vẫn truy cập được tên bảng, region, data_merges. |
| 2026-12-01 | P4 | Ngày lưu trong `rows` là chuỗi ISO `yyyy-mm-dd` (có giờ khác 0 thì `yyyy-mm-dd HH:MM[:SS]`); chuỗi d/m/y đọc ngày trước, chỉ đảo khi số đầu ≤12 và số thứ hai >12; năm 2 chữ số: <70 → 20xx. | Người dùng chọn chuỗi ISO; P5 in thẳng, AI đọc không nhầm ngày/tháng. |
| 2026-12-01 | P4 | Dấu thập phân quyết định THEO CẢ CỘT bằng bỏ phiếu: có cả `.` và `,` thì dấu sau cùng là thập phân; ≥2 dấu chấm → VN, ≥2 dấu phẩy → EN; 1 dấu mà sau không đúng 3 chữ số → dấu đó là thập phân; "1.500"/"1,500" mơ hồ không bỏ phiếu. Hòa/không phiếu → VN. Lõi không khớp kiểu của cột thì giữ chuỗi. Chi tiết ở docstring `transform/clean.py`. | Đúng yêu cầu "xét cả cột"; mặc định VN vì người dùng mục tiêu ở Việt Nam. |
| 2026-12-01 | P4 | Ô trống: `""` và `NULL_MARKERS` ("-", "--", "—", "–", "N/A", "NA", "#N/A", "null", "none", "...", "…") thành None. Bỏ dòng trống hoàn toàn sau làm sạch; chỉ bỏ cột trống khi tên là tên tự sinh `Cột_X` (cột có tên thật như "Ghi chú" được giữ dù trống). Ô công thức thiếu cache không bị coi là trống. | Cột có tên mà trống vẫn mang thông tin cho AI; không mất cột tính toán của file openpyxl sinh. |
| 2026-12-01 | P4 | Chuỗi số bắt đầu bằng 0 theo sau là chữ số ("0912…", "001") giữ nguyên chuỗi; cột suy ra kiểu text thì mọi ô chữ giữ chuỗi gốc (không đổi "123" thành số). Chuỗi "true"/"false" → bool; "Có"/"Không" vẫn là chữ. | Tránh mất số 0 đầu của mã/số điện thoại; "Có/Không" thường là danh mục. |
| 2026-12-01 | P4 | Suy kiểu: nhóm chiếm ≥80% ô không trống (không tính dòng tổng) là kiểu cột, không đủ → mixed. Nhóm số: phần trăm > 1/2 → percent; có ký hiệu tiền (giá trị, number_format, hoặc tên cột kiểu "(VNĐ)") → currency; toàn số nguyên → integer (float nguyên đổi về int); còn lại number. Cột không có giá trị (toàn công thức thiếu cache) suy từ number_format. Tiền tệ lưu mã ISO (VND, USD, EUR). | Ngưỡng ở hằng số đầu module; totals.xlsx cột Thực lĩnh vẫn có kiểu integer dù không có cache. |
| 2026-12-01 | P4 | Cột tính toán: ≥50% ô dữ liệu có công thức; công thức mẫu thay số dòng tương đối bằng dòng hiện tại thành `{r}` (bỏ qua tham chiếu `$`, chuỗi trong ngoặc kép). | Ngắn gọn cho AI: "=C{r}+D{r}". |
| 2026-12-01 | P4 | Dòng tổng: ô có dữ liệu đầu tiên (bỏ dấu, viết thường) bắt đầu bằng "tong cong", "tong so", "total", "grand total", "subtotal" (theo sau không phải chữ cái), hoặc đúng "tong"/"cong" (cho phép kèm ":", "(…)", "-"); hoặc có công thức SUM/SUBTOTAL với vùng ≥2 dòng nằm hoàn toàn phía trên và chạm phần dữ liệu. | "Cộng tác viên", "Tổng hợp" không bị nhận nhầm; dòng tổng không chữ vẫn nhận nhờ công thức. |
| 2026-12-01 | P4 | Lỗi Excel (`ERROR_VALUES`: #DIV/0!, #REF!, #VALUE!, #NAME?, #NUM!, #NULL!, #N/A, #SPILL!, #CALC!…) giữ nguyên chuỗi trong `rows`, KHÔNG tính khi suy kiểu cột, đếm vào trường mới `ColumnInfo.errors` (thống kê tính vào `missing`). "#N/A" chuyển từ ô trống sang lỗi; "N/A" gõ tay vẫn là ô trống. | Một vài ô lỗi không làm cột số thành mixed; AI vẫn thấy ô nào bị lỗi. |
| 2026-12-01 | P4 | Dòng tổng theo công thức mở rộng: SUM/SUBTOTAL với vùng `C2:C5`, ô rời `C2,C3,C4`, kết hợp, vùng cả cột `C:C`; các dòng tham chiếu (≥2 dòng khác nhau) phải nằm hoàn toàn phía trên (tổng cuối bảng) hoặc phía dưới (tổng đầu bảng) và giao phần dữ liệu `[first_data_row, region.max_row]`; bỏ qua tham chiếu sang sheet khác (`!`). `is_total_formula` thêm tham số `last_data_row`. | Dòng tổng bị sót thì AI dễ cộng trùng; theo lời khuyên chỉ sửa 2A/6A trước P5, các hạn chế khác chờ file thật. |
| 2026-12-01 | P4 | Sửa code P3 (đã báo và được đồng ý): thêm export vào `transform/__init__.py`, thêm `CleanTable`/`ColumnInfo`/`ColumnKind`/`ColumnStats` vào `transform/models.py`, thêm cờ `--clean` cho lệnh debug (đầu ra mặc định không đổi). | Đúng kiến trúc "mô hình ở models.py"; P5 import `from excel2md.transform import clean_table`. |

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
- P3: dòng tiêu đề nhiều tầng KHÔNG có ô gộp và toàn chữ trên bảng toàn chữ (đặc biệt CSV, nơi mọi giá trị là chuỗi) chỉ được nhận 1 tầng, vì kiểu dòng thứ 2 "khớp" các dòng bên dưới. Ngược lại, bảng ngắn (vài dòng dữ liệu) dưới tiêu đề nhiều tầng không gộp có thể bị tính kiểu phổ biến lẫn với dòng tiêu đề.
- P3: tiêu đề cột là số (năm 2024, 2025…) hoặc ngày dễ bị coi là dòng dữ liệu ở tầng thứ 2 trở đi. Dòng nhóm (section) có ô gộp ngang ngay dưới tiêu đề (ví dụ "Khoa CNTT" gộp A:D) có thể bị nhận nhầm là một tầng tiêu đề.
- P3: luật tên bảng có thể tách nhầm khi tiêu đề cột thật chỉ có một ô ở dòng đầu (vùng ≥3 cột). Một ô gộp ngang phủ ≥80% nhưng chưa kín (ví dụ 4/5 cột) cũng bị coi là tên bảng.
- P3: dòng chỉ nằm trong ô gộp dọc/khối mà không có ô riêng bị bỏ khỏi `rows` (coi là dòng trống). Ô gộp dọc trong dữ liệu không được ghi vào metadata (chỉ ô gộp ngang).
- P4: ô công thức thiếu cache (file do openpyxl sinh) vẫn là None nên thống kê cột tính toán rỗng (`count=0`) và dòng tổng không có giá trị; chưa tự tính lại công thức.
- P4: dấu phân cách quyết định theo từng cột, chưa xét cả bảng/file. Cột chỉ có giá trị mơ hồ kiểu "1,500" (một dấu phẩy, 3 chữ số sau) theo mặc định VN sẽ thành 1.5, sai nếu file thật theo kiểu Mỹ. Số chỉ có 1 dấu chấm + 3 chữ số trong file EN không có bằng chứng khác cũng bị đọc thành hàng nghìn.
- P4: ngày dạng chữ ("29 tháng 11 năm 2026", "Nov 29, 2026") và giờ đứng riêng chưa được nhận là ngày (giờ `datetime.time` thành chuỗi "HH:MM", kiểu text). Ngày kiểu số serial (số 46000 với định dạng General) không được đổi.
- P4: ký hiệu tiền chỉ nhận VND/USD/EUR; số có chữ đơn vị khác ("10 kg", "5 triệu") giữ nguyên chuỗi. "triệu"/"tỷ" chưa được nhân hệ số.
- P4: phát hiện dòng tổng chưa phân biệt dòng tổng phụ (subtotal) với tổng chung (mọi dòng tổng đều bị loại khỏi thống kê). SUM lồng nhiều tầng ngoặc bên trong đối số (`SUM(IF(...))`) không được xét.
- P4: cột lũy kế kiểu `=SUM(C$2:C4)` ở dòng 5 (cộng các dòng phía trên, không gồm dòng hiện tại) sẽ làm MỌI dòng bị nhận là dòng tổng. Hiếm gặp; nếu gặp ở file thật thì thêm luật "nhiều dòng liên tiếp cùng một công thức tổng → không phải dòng tổng".
- P3: chưa xử lý bảng xoay ngang (tiêu đề nằm ở cột đầu), tiêu đề ở bên trái nhiều tầng, và vùng chứa 2 bảng sát nhau (hạn chế P2) vẫn bị làm phẳng như một bảng.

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
- Dùng transform: `from excel2md.transform import flatten_region, flatten_sheet, FlatTable`; `flatten_sheet(sheet, detect_regions(sheet))` bỏ qua vùng DESCRIPTION. Chỉnh heuristic ở hằng số đầu `transform/headers.py`.
- P4 (làm sạch): `FlatTable.rows` là giá trị thô. Để lấy `number_format`/`data_type`/`formula` của một ô, dùng `sheet.get(table.source_rows[i], table.source_cols[j])`. Với ô được điền xuống từ ô gộp dọc thì `sheet.get` trả None: dùng `MergeMap(sheet.merged_ranges, table.region).cell_at(sheet, r, c)` để lấy ô gốc. Ô công thức thiếu cache có giá trị `None` trong `rows`. Dòng tổng (totals.xlsx dòng 6) có `data_merges=[(6,1,6,2)]`, có thể dùng làm dấu hiệu khi đánh dấu dòng tổng.
- P5: in `FlatTable.title` (nếu có) cạnh tiêu đề bảng, ví dụ "## Bảng 1: BẢNG ĐIỂM… (vùng A1:K10)"; cột "Dòng" lấy từ `source_rows`; có thể ghi chú ô gộp ngang trong `data_merges`.
- P4 (làm sạch): giá trị CSV toàn là chuỗi ("1.000.000", "12,5%"); xlsx có số thật kèm `number_format`. Ngày đọc ra `datetime`.
- P5: đưa `Workbook.warnings` vào front matter; cân nhắc tự tính công thức đơn giản (SUM, phép + * giữa ô) khi `value_missing`.
- Cần một file .xls thật (lưu từ Excel/LibreOffice) bỏ vào fixtures/real/ để bỏ skip test xls. Có thể cân nhắc thêm xlwt vào nhóm dev để generate_fixtures.py sinh .xls (phải báo trước vì sửa code P0).
- Thêm file mẫu mới: sửa generate_fixtures.py (thêm vào dict FIXTURES), chạy lại script, cập nhật danh sách trong tests/test_fixtures.py.
- Dùng clean (P4): `from excel2md.transform import clean_table, CleanTable, ColumnKind`; luôn truyền `sheet` (`clean_table(flat, sheet)`) để có number_format, công thức mẫu và dòng tổng theo SUM. Chỉnh heuristic ở hằng số đầu `transform/clean.py` (`TYPE_MAJORITY`, `FORMULA_MAJORITY`, `NULL_MARKERS`, `CURRENCY_SYMBOLS`, `TOTAL_PREFIXES`, `TOTAL_EXACT`). Xem nhanh: `uv run python -m excel2md.transform <file> --clean`.
- P5 (Markdown): bảng "Cấu trúc" lấy từ `CleanTable.columns` (Kiểu = `kind.value`, Ghi chú = đơn vị `currency`, công thức mẫu `formula`, số ô trống `empty`, số ô lỗi `errors`); dòng "Dữ liệu: (N dòng, dòng X là dòng tổng)" dùng `len(rows)` và `total_source_rows`; cột "Dòng" dùng `CleanTable.source_rows` (đã bỏ dòng trống, KHÁC `flat.source_rows`). Phần trăm trong `rows` là số thập phân (0.125): khi in nên đổi lại "12,5%". Thống kê cho bảng rút gọn lấy từ `stats`. Định dạng số khi in (dấu phân cách) là việc của P5.
- P5/P6: khi tự tính công thức thiếu cache, nên làm TRƯỚC `clean_table` (điền vào Cell.value) để thống kê và dòng tổng có số.
- Ghi nhớ đặc điểm từng file mẫu: three_level_header.xlsx là A1:K10 (tên bảng dòng 1, tiêu đề 3 tầng dòng 2-4, dữ liệu dòng 5-10); offset.xlsx bắt đầu từ C5; multi_table.xlsx có bảng 1 ở A1:C5, dòng 6 trống, bảng 2 ở A7:C10; admin_form.xlsx có bảng ở A7:F13, chữ ký từ dòng 16; totals.xlsx có dòng tổng ở dòng 6 (A6:B6 gộp).

## Nhật ký (mới nhất ở trên)
- 2026-12-01 — P4 bổ sung: ô lỗi Excel không làm hỏng kiểu cột (`ColumnInfo.errors`); dòng tổng theo công thức nhận thêm ô rời, `C:C`, tổng đầu bảng, bỏ qua sheet khác; 16 test mới; tổng 246 qua, 1 skip, ruff sạch. Các hạn chế khác chờ file thật (P7a).
- 2026-12-01 — Xong P4: `transform/clean.py` (làm sạch khoảng trắng/ô trống, số kiểu VN quyết định theo cả cột, %, tiền tệ, ngày ISO, suy kiểu cột, công thức mẫu, dòng tổng theo chữ và SUM/SUBTOTAL, thống kê), CleanTable/ColumnInfo, cờ `--clean` cho lệnh debug, 77 test mới; tổng 230 qua, 1 skip, ruff sạch.
- 2026-11-30 — Xong P3: module transform (tách tên bảng, đếm tầng tiêu đề, làm phẳng tiêu đề nhiều tầng, điền ô gộp dữ liệu, FlatTable, lệnh debug `python -m excel2md.transform`), file mẫu three_level_header.xlsx, 34 test mới; tổng 153 qua, 1 skip, ruff sạch.
- 2026-11-30 — Xong P2: module detect (ma trận numpy + ndimage.label 8 hướng, gộp bbox, heuristic TABLE/DESCRIPTION, lệnh debug `python -m excel2md.detect`), 40 test mới; tổng 119 qua, 1 skip, ruff sạch.
- 2026-11-29 — Xong P1: module reader (xlsx/xls/csv, ReaderError tiếng Việt, lệnh debug `python -m excel2md.reader`), 57 test mới (+1 skip); tổng 79 qua, 1 skip (chưa có .xls), ruff sạch.
- 2026-11-29 — Xong P0: cài môi trường, khởi tạo core/ (uv, excel2md), khung thư mục, 11 file mẫu và test (22 test qua, ruff sạch).
- 2026-11-29 — Tạo file tiến độ.
