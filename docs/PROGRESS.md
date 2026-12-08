# Tiến độ ExcelMind

Cập nhật lần cuối: 2026-12-08

## Các phân đoạn
- [x] P0 Khởi tạo dự án
- [x] P1 Đọc file Excel
- [x] P2 Phát hiện vùng bảng
- [x] P3 Ô gộp và tiêu đề nhiều tầng
- [x] P4 Làm sạch và chuẩn hóa
- [x] P5 Xuất Markdown và CLI
- [x] P6 Hỏi đáp AI qua dòng lệnh
- [x] P7a Bộ dữ liệu đánh giá
- [x] P7b Chạy đánh giá và phân tích kết quả
- [x] P7c Sửa sau đánh giá (nối mảnh bảng, dòng tổng nhóm, công cụ truy vấn) + đo lượt 2
- [x] P7d Phương pháp chính ExcelMind + truy vấn (ngữ cảnh gọn) + đối chứng CSV thô + truy vấn
- [x] P8 Máy chủ JSON-RPC
- [x] P9 Khung VS Code Extension
- [x] P10 Theo dõi file và cập nhật từng phần
- [x] P11a Webview xem trước
- [x] P11b Khung chat
- [x] P12 Hoàn thiện và đóng gói

## Đang làm
- (trống) — P12 xong 2026-12-08: hết các phân đoạn giai đoạn 1. Việc còn lại: người dùng chạy
  docs/MANUAL_TEST.md và báo lỗi; chèn ảnh chụp màn hình vào README.md / extension/README.md.

## Kết quả đánh giá P7d (PHƯƠNG PHÁP CHÍNH: ExcelMind + truy vấn; split test)
Cùng model gemini/gemini-3.5-flash-lite, temperature 0, cùng system prompt, 240 câu test synthetic.
File: `eval/results/2026-12-07_gemini-3.5-flash-lite.csv` (6 chế độ × 352 câu dev+test),
`eval/analysis.ipynb`. "ExcelMind + truy vấn" = `ours_tools_lite` (ngữ cảnh gọn + query_table, đúng
như `ask(tools=True)`); "CSV thô + truy vấn" = đối chứng `raw_csv_tools` (cùng công cụ, cùng vòng
lặp, nhưng bảng pandas đọc thô, không qua P2–P4).

| Chế độ | Test đúng | Dev đúng | Token vào TB | TB file large |
|---|---|---|---|---|
| CSV thô | 88,8% | 82,1% | 7.484 | 92.883 |
| MarkItDown | 89,6% | 82,1% | 7.778 | 92.957 |
| ExcelMind (không công cụ) | 89,2% | 88,4% | 2.772 | 9.634 |
| ExcelMind + truy vấn, ngữ cảnh đủ | 100% | 100% | 8.512 | 28.979 |
| **ExcelMind + truy vấn (chính)** | **99,2% (238/240)** | **100%** | **5.879** | **5.237** |
| CSV thô + truy vấn (đối chứng) | 86,2% | 84,8% | 28.763 | 273.990 |

McNemar (hai phía, test): chính vs CSV thô 27/2 câu chỉ một bên đúng, vs MarkItDown 25/2, vs đối
chứng 32/1 — đều p<0,001; bỏ noise+large vẫn p≤0,001. ExcelMind không công cụ vs baseline p=1,0.

Đọc kết quả:
- Phần xử lý cấu trúc (P2–P4) là điều kiện để công cụ truy vấn có ích: cùng công cụ mà chạy trên
  dữ liệu thô chỉ 86,2% (thấp hơn cả không công cụ), sai nhiều ở form 50%, multi_header 75%,
  offset 77,8%, cross_sheet 77,8%; còn tốn token gấp ~5 lần (file large ~274.000/câu vì gửi lại CSV
  ở mỗi lượt gọi).
- Phương pháp chính đúng 99,2% với token vào TB bằng ~0,8 baseline, file large ~1/18 baseline; 100%
  ở mọi loại câu trừ compare 97,8% và filter 97,7%.
- 2 câu sai đều là file nhiều bảng/sheet mà câu hỏi cần xét MỌI bảng (26_bang_luong-q2,
  30_khao_sat-q5): query_table truy vấn 1 bảng/lần, AI gộp sót một bảng. Ngữ cảnh đủ thì AI thấy
  hết nên đúng.
- Hạn chế: (1) câu hỏi synthetic, chưa có câu real; (2) test đã dùng ở lượt 1–2, hướng sửa P7c/P7d
  có biết lỗi test lượt trước (chỉ chỉnh trên dev); (3) Gemini temp 0 không tất định (±2–4
  câu/chế độ); (4) đối chứng được gọi lại 24 câu rỗng trước khi sửa quy tắc cache (~6 câu chuyển
  đúng) — thiên vị CÓ LỢI cho đối chứng; (5) độ trễ đo trên bản free (15 lượt/phút) không đại diện;
  (6) file nhỏ: chế độ công cụ tốn hơn baseline (trung vị 4.738 so với 1.824) vì ≥2 lượt gọi và
  ~1.500–2.000 token cố định/lượt (prompt + mô tả công cụ).

## Kết quả đánh giá LƯỢT 2 (P7c, sau sửa; split test, lượt đo thứ 2)
Cùng model/prompt/240 câu như lượt 1. File: `eval/results/2026-12-04_gemini-3.5-flash-lite.csv`
(dev + test, 1.408 dòng), `eval/analysis.ipynb`. Chế độ mới `ours_tools` = ExcelMind + công cụ
query_table (AI gọi truy vấn, Python tính trên dữ liệu đã làm sạch).

| Nhóm (số câu) | CSV thô | MarkItDown | ExcelMind | ExcelMind + truy vấn |
|---|---|---|---|---|
| Toàn bộ (240) | 88,8% | 89,6% | 89,2% (lượt 1: 84,2%) | **100%** |
| Bỏ noise + large (174) | 89,7% | 90,2% | 91,4% | 100% |
| noise (51) | 90,2% | 92,2% | 94,1% (lượt 1: 70,6%) | 100% |
| large (15) | 73,3% | 73,3% | 46,7% | 100% |
| Token vào TB (toàn bộ) | 7.484 | 7.778 | 2.772 | 8.580 |
| Token vào TB (large) | 92.883 | 92.957 | 9.634 | 28.979 |

Theo loại câu, ours_tools 100% ở cả 6 loại; ours: aggregate 86,0%, filter 76,7%, count 86,4% (baseline
79–86%). McNemar (hai phía): ours_tools hơn cả hai baseline p<0,001 (27 và 25 câu chỉ nó đúng, 0 câu
ngược lại); ours (không công cụ) vs baseline p=1,0 (ngang). Dev (đã dùng để chỉnh): 82,1 / 82,1 /
88,4 / 100%.

Đọc kết quả trung thực:
- Sửa P2 (nối mảnh bảng) xóa được điểm yếu noise: 70,6% → 94,1%.
- ExcelMind không công cụ vẫn NGANG baseline (không thắng có ý nghĩa) và vẫn kém ở file large (ngân
  sách 30.000 token → 15 câu bị rút gọn ngữ cảnh), bù lại dùng ~1/3 token toàn bộ, ~1/10 ở file lớn.
- Công cụ truy vấn là thay đổi quyết định: mọi lỗi tính/lọc/đếm của model biến mất. Token vào TB
  ngang baseline trên toàn bộ (nhiều lượt gọi), nhưng ~1/3 baseline ở file lớn. Độ trễ TB 30 giây/câu
  (gồm cả chờ giới hạn tốc độ 15 lượt/phút của bản free, nhiều lượt gọi/câu) — số tuyệt đối không đại
  diện cho dùng thật.
- Hạn chế: (1) lượt 2 KHÔNG phải test "sạch": các sửa đổi được thúc đẩy bởi phân tích lỗi test lượt 1
  (chỉ chỉnh tham số trên dev, nhưng hướng sửa biết từ test); (2) câu hỏi synthetic sinh bằng code đúng
  các phép mà công cụ hỗ trợ (đếm/tổng/TB/lọc/top-k) → 100% có thể cao hơn thực tế; cần câu real;
  (3) Gemini temperature 0 không tất định (±2–4 câu/chế độ giữa các lần chạy, xem
  `results/_repeat_dev_2026-12-03_*.csv`) → chênh lệch dưới ~2 điểm % giữa raw/md/ours là nhiễu.

## Kết quả đánh giá LƯỢT 1 (P7b, kết quả chính trên split test)
Model gemini/gemini-3.5-flash-lite, temperature 0, cùng prompt; 240 câu synthetic (46 file), chưa có
câu real. File: `eval/results/2026-12-02_gemini-3.5-flash-lite.csv`, `eval/analysis.ipynb`.

| Nhóm (số câu) | CSV thô | MarkItDown | ExcelMind | Token vào TB (raw / md / ours) |
|---|---|---|---|---|
| Toàn bộ (240) | 88,8% | 89,6% | 84,2% | 7.484 / 7.778 / 2.893 |
| Bỏ noise + large (174) | 89,7% | 90,2% | 91,4% | 1.841 / 2.110 / 2.354 |
| noise (51) | 90,2% | 92,2% | 70,6% | |
| large (15) | 73,3% | 73,3% | 46,7% | 92.883 / 92.957 / 9.634 |

McNemar (chính xác, hai phía): toàn bộ — ours kém markitdown p=0,047, kém raw_csv p=0,09; bỏ
noise+large — chênh lệch KHÔNG có ý nghĩa (p 0,63 / 0,80); noise — ours kém rõ (p<0,01).
Kết luận trung thực: với model này, trên file "sạch" ExcelMind NGANG baseline (không thắng có ý
nghĩa), dùng token tương đương; với file lớn dùng ít token hơn ~10 lần nhưng đúng ít hơn; thua rõ ở
file noise do lỗi tách vùng P2. Theo loại câu (test): lookup 100%, count 86,4% ngang baseline; filter
65,1% (baseline 81,4%) và aggregate 72,1% (~80%) thấp hơn. Dev (đã dùng để chỉnh): ours 83,0%, baseline 82,1%.
38 câu ours sai trên test: 15 noise (P2), 8 large (ngân sách/chọn dòng), còn lại lỗi tính/lọc của
model (đa số baseline cũng sai hoặc chỉ một baseline đúng).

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
| 2026-12-01 | P5 | `Document(source, sheets, warnings, updated)` + `SheetDoc(name, hidden, descriptions, tables, formulas)` + `ConvertOptions` đặt ở `export/models.py`. `pipeline.convert(path, options)` = `read_workbook` + `build_document(wb, options)`; `build_document` nhận Workbook để test bằng sheet giả lập. Lỗi một sheet (ngoài ReaderError) thành cảnh báo, không làm hỏng cả file; sheet ẩn bị bỏ qua (cảnh báo) trừ khi `include_hidden`; sheet trống vẫn in kèm cảnh báo. | Mọi cảnh báo nằm trong front matter; pipeline không phụ thuộc CLI. |
| 2026-12-01 | P5 | Giá trị in dạng máy đọc: số không phân cách hàng nghìn, thập phân `.`, không ký hiệu mũ; phần trăm nhân 100 (làm tròn 10 chữ số) + `%`; ngày ISO; bool `TRUE`/`FALSE`; ô lỗi giữ nguyên; đơn vị tiền chỉ ghi ở bảng Cấu trúc. Thoát dấu gạch đứng thành `\|`, xuống dòng\|`, xuống dòng -> `<br>` (cả tên cột, ghi chú). | Người dùng đồng ý: AI và bộ chấm điểm đọc không nhầm, nhất quán với ngày ISO ở P4. |
| 2026-12-01 | P5 | Mô tả và bảng xếp theo vị trí (min_row, min_col) trên sheet; mô tả nhiều dòng là blockquote nhiều dòng (dòng đầu có "Thông tin mô tả:"). Tên bảng in trong tiêu đề "## Bảng n: <tên> (vùng …)". Ghi chú cột: `đơn vị: VND; công thức: =C{r}+D{r}; k ô trống; k ô lỗi`. | Giữ bối cảnh: quốc hiệu/tiêu đề đứng trước bảng, chữ ký đứng sau. |
| 2026-12-01 | P5 | `--include-formulas`: ô có công thức in `giá trị (=công thức)`, thiếu cache thì chỉ in công thức. Mặc định tắt. | Người dùng đồng ý; giúp AI thấy công thức ở file chưa lưu bằng Excel. |
| 2026-12-01 | P5 | Rút gọn khi số dòng > `max_rows`: giữ 20 dòng đầu, 5 dòng cuối VÀ mọi dòng tổng, chỗ lược là dòng `…`; bảng thống kê các cột số (Số giá trị, Trống, Nhỏ nhất, Lớn nhất, Trung bình làm tròn 4 chữ số, Tổng); cột phần trăm bỏ trống ô Tổng. Hằng số `HEAD_ROWS`, `TAIL_ROWS`, `DEFAULT_MAX_ROWS` ở `export/models.py`. | Dòng tổng ở giữa bảng không bị mất; cộng tỉ lệ vô nghĩa. |
| 2026-12-01 | P5 | Front matter bằng `yaml.safe_dump` (allow_unicode, giữ thứ tự): `source` là TÊN file (không phải đường dẫn), `updated` là thời điểm chuyển đổi (ISO, có múi giờ), `sheets` là các sheet đã xuất. | Golden không phụ thuộc máy; không lộ đường dẫn cá nhân. |
| 2026-12-01 | P5 | CLI (Typer): `excel2md convert <file hoặc thư mục> [-o] [--max-rows] [--include-formulas] [--include-hidden]`, `-v` ở lệnh gốc. Thư mục quét đệ quy, bỏ `~$`; `--out` là thư mục đích (giữ thư mục con) hoặc file `.md` khi vào là một file; mặc định `<tên>.md` cạnh file gốc; trùng tên khác đuôi thì file sau là `a.xlsx.md`. Lỗi in "Lỗi: …" ra stderr, mã thoát 1 nếu có file lỗi. File ghi UTF-8, xuống dòng LF. | Đúng yêu cầu; một file hỏng không chặn cả thư mục. |
| 2026-12-01 | P5 | Sửa code P0 (đã báo trước): xóa `main()` mẫu trong `excel2md/__init__.py`; sửa tay `[project.scripts]` thành `excel2md = "excel2md.cli:run"`. `run()` đặt stdout/stderr UTF-8 rồi gọi `app()`. | Gọi thẳng `app` thì `excel2md --help` lỗi `UnicodeEncodeError` trên console cp1252 (help in trước callback). uv không có lệnh sửa mục scripts. |
| 2026-12-01 | P5 | Test golden: `tests/golden/<tên>.md` cho 12 file mẫu (tùy chọn mặc định), `multi_sheet_options`/`totals_options` (include_formulas + include_hidden) và `large_table` (230 dòng giả lập, có dòng tổng, ô chứa `|` và xuống dòng). So sánh bỏ dòng `updated:`; cập nhật bằng `uv run pytest --update-golden` (cờ khai báo ở `tests/conftest.py`). | Thấy ngay mọi thay đổi đầu ra khi sửa heuristic P2–P4; người dùng duyệt diff golden trước khi commit. |
| 2026-12-01 | P5 | Dòng tổng được đánh dấu ngay trong cột Dòng (`6 (tổng)`, hằng `TOTAL_MARK`). Thêm `ColumnInfo.uncached` (sửa code P4, đã báo và được đồng ý): số ô công thức thiếu cache, VẪN được tính trong `empty` để giữ nghĩa cũ; Markdown ghi `k ô trống` (= empty − uncached) và `k ô công thức chưa có kết quả tính sẵn` riêng. | AI hay cộng trùng dòng tổng khi đọc từng dòng; ghi chú "ô trống" sai khiến AI khẳng định cột tính toán trống. |
| 2026-12-01 | P6 | Gói `ai/`: `config.py` (EXCEL2MD_MODEL, EXCEL2MD_TOKEN_BUDGET, `.env` tìm bằng `find_dotenv(usecwd=True)`, không ghi đè biến có sẵn; tham số dòng lệnh ưu tiên hơn), `context.py`, `prompts.py`, `qa.py`. API key do LiteLLM tự đọc từ biến môi trường, code không chạm tới. Mở rộng `core/.env.example` có từ P0 (thêm ví dụ Ollama, ngân sách token); `.env` đã có trong .gitignore từ P0. | Không lộ key; `.env` đặt ở `core/` theo quy ước P0 (đặt ở thư mục cha cũng được tìm thấy). |
| 2026-12-01 | P6 | `import litellm` mất ~10–40 giây nên chỉ import trong `import_litellm()` khi gọi model/đếm token; đặt `LITELLM_LOCAL_MODEL_COST_MAP=True` (không tải bảng giá qua mạng) và `suppress_debug_info=True` (không in "Provider List…" ra màn hình). | `excel2md convert` không bị chậm; đầu ra `ask` sạch. |
| 2026-12-01 | P6 | Ngữ cảnh vượt ngân sách: giữ front matter, mô tả, phần Cấu trúc và dòng "Dữ liệu: (N dòng…)" của MỌI bảng; điểm khớp = 3 × số từ khóa khớp tên bảng/tên cột + 1 × số từ khóa chỉ khớp giá trị; bảng điểm cao thêm dữ liệu trước (tham lam, đếm lại token cả ngữ cảnh sau mỗi lần thêm). Bảng khớp mà dữ liệu đầy đủ không vừa → chỉ gửi dòng khớp từ khóa + dòng tổng + bảng Thống kê. Mỗi bảng bị lược có ghi chú (không khớp / khớp nhưng hết ngân sách / chỉ một phần) và một ghi chú chung đầu ngữ cảnh. | Đúng yêu cầu "toàn bộ Cấu trúc + bảng khớp"; câu hỏi tra cứu một dòng trong bảng lớn vẫn trả lời được; AI biết rõ phần nào thiếu để báo người dùng. |
| 2026-12-01 | P6 | Từ khóa: bỏ dấu (đ → d), viết thường, tách từ `\w+`; bỏ từ dừng (`STOPWORDS`), chữ < 2 ký tự, số < 3 chữ số; thêm cặp hai từ liền nhau khi cả hai không là từ dừng ("ke toan", "ha noi"). Khớp theo NGUYÊN TỪ (không khớp "an" trong "Lan"). Hằng số ở đầu `ai/context.py`. | Tiếng Việt nhiều từ hai âm tiết; khớp nguyên từ tránh chọn nhầm bảng. Từ đa nghĩa khi bỏ dấu (lương/lượng, năm/Nam, tính/tỉnh, kế) KHÔNG đưa vào từ dừng. |
| 2026-12-01 | P6 | `ask(document, question, model, stream=False, token_budget, max_rows, count_tokens)`: không stream trả `Answer(text, model, input_tokens, output_tokens, elapsed, context)`; stream trả `AnswerStream` (lặp nhận chuỗi, xong có `.answer`), gửi `stream_options={"include_usage": True}`; thiếu usage thì tự đếm bằng `token_counter`. temperature 0. Lỗi LiteLLM đổi thành `AIError` tiếng Việt theo tên lớp (xét cả lớp cha), không đưa nội dung lỗi gốc (có thể chứa key) ra người dùng. | Generator thuần không trả được số token sau khi xong; một lớp bọc đơn giản dùng được cho cả CLI và JSON-RPC (P8). |
| 2026-12-01 | P6 | System prompt (`ai/prompts.py`): chỉ dùng dữ liệu cung cấp; nguồn dạng (Sheet X, dòng Y) theo cột "Dòng"; không cộng dòng "(tổng)"; nói rõ khi dữ liệu rút gọn (…, "đã rút gọn", "không được gửi", "chỉ gửi các dòng") hoặc không đủ (kể cả ô công thức chưa có kết quả); ghi phép tính; số tiền in phân cách hàng nghìn bằng dấu chấm. Dữ liệu bọc trong thẻ `<du_lieu>`. | Đúng 4 yêu cầu của phân đoạn, thêm quy tắc giúp chấm điểm P7. |
| 2026-12-01 | P6 | CLI `excel2md ask <file> "<câu hỏi>" [--model/-m] [--no-stream] [--max-rows]`: câu trả lời ra stdout, dòng thống kê (model, token vào/ra, thời gian, tình trạng rút gọn) ra stderr. Test thay `litellm` bằng module giả trong `sys.modules` (không gọi mạng, không import litellm thật). | Dễ dùng trong script (`> kq.txt` chỉ lấy câu trả lời); test nhanh, không tốn tiền. |
| 2026-12-01 | P7a | Bộ dữ liệu sinh bằng script riêng trong `eval/generator/`, KHÔNG đọc/import `core/src`. Mỗi file: (a) `domains.py` tạo DataFrame phẳng (ground truth), cột tính toán tính bằng ĐÚNG biểu thức sẽ ghi vào Excel (`eval_formula`, có `ROUND` + làm tròn nửa lên giống Excel); (b) `layouts.py` trình bày theo đặc điểm bố cục và trả về vị trí từng ô. Đáp án do `questions.py` tính bằng pandas từ dữ liệu gốc (không có dòng cộng/tổng). | Kết quả đánh giá khách quan; công thức trong file và đáp án không thể lệch nhau. |
| 2026-12-01 | P7a | Máy có Microsoft Excel 16.0: `excel_recalc.py` (pywin32, `DispatchEx`) mở 42 file xlsx có công thức, `CalculateFull` rồi lưu → mọi ô công thức có giá trị cache. Không có Excel (hoặc `--no-excel`): dòng cộng/tổng ghi số, cột tính toán vẫn là công thức và file gắn nhãn `formula_no_cache` (đã chạy thử nhánh này: verify qua). | Đúng yêu cầu; dataset phản ánh file người dùng thật (đã lưu bằng Excel). |
| 2026-12-01 | P7a | Kế hoạch 60 file cố định trong `build.py` (`PLAN`): mỗi đặc điểm xuất hiện 8–14 lần (simple 5, chỉ file không có đặc điểm khác). Lĩnh vực gán tự động, cân bằng (9–11 file/lĩnh vực), có ràng buộc: `totals` không dùng bảng điểm (điểm không cộng được), `large` chỉ dùng bảng điểm/bảng lương (đủ họ tên không trùng cho 500–2000 dòng). CSV: 5 file UTF-8 BOM (`,`), 3 file cp1258 (`;`, dấu thanh dạng tổ hợp, luôn kèm vn_formats). | Phân bố đều đặc điểm bố cục; khóa tra cứu (họ tên, tên vật tư…) luôn duy nhất để câu lookup/compare có một đáp án. |
| 2026-12-01 | P7a | Câu hỏi: 6 loại, mỗi loại 3–4 mẫu diễn đạt; tên cột gọi tự nhiên ("điểm cuối kỳ học kỳ 2", "lương thực lĩnh"); số trong câu viết kiểu VN ("1.500.000 đồng", "23,5"); cột triệu đồng thêm "(đơn vị: triệu đồng)". Ngưỡng so sánh là số "tròn" nằm HẲN giữa hai giá trị liền kề nên "lớn hơn"/"từ … trở lên" cùng đáp án. Câu max/min, top-k chỉ sinh khi không hòa. Phân bố loại được cân toàn cục; cross_sheet chỉ ở file multi_sheet (1–2 câu/file). | Đáp án duy nhất, không mơ hồ; chấm tự động được. |
| 2026-12-01 | P7a | Định dạng đáp án: number/percent (percent theo đơn vị %, ví dụ 85.3) kèm tolerance tuyệt đối (0 cho đếm/tổng số nguyên; 0.01 cho trung bình/số thập phân; 1 cho trung bình ≥ 1000); text; list (không xét thứ tự, ≤ 5 mục); date ISO. Câu cross_sheet có `sheet` là danh sách 2 sheet, CSV có `sheet: null`. | Bộ chấm P7b so số theo sai số, so chữ/danh sách sau chuẩn hóa. |
| 2026-12-01 | P7a | Split theo FILE, phân tầng theo đặc điểm đầu tiên của file, chia theo từng đợt (`SPLIT_BATCHES`): đợt 1 (60 file) tỉ lệ 0,3 → 18 dev/42 test; đợt bổ sung (8 file) tỉ lệ 0,5 → mỗi cặp đặc điểm mới có đúng 1 file dev. Tổng: dev 22 file/112 câu, test 46 file/240 câu (dev 32%). | Dev đủ mọi nhóm bố cục để chỉnh thuật toán; test không bị lộ; thêm file không làm đổi split cũ. |
| 2026-12-02 | P7b | Model đánh giá `gemini/gemini-3.5-flash-lite`. gemini-2.5-flash không còn mở cho key mới (404); mọi bản Flash 3.x (3.5–3.8) trả 503 "high demand" liên tục khi chạy; Flash-Lite trả lời ổn định (~1–3 s). Model mặc định của run_eval.py là gemini-3.8-flash (dùng `--model` để chọn). | Chạy được ngay, hạn mức miễn phí cao hơn; cache và tên file kết quả theo model nên chạy lại bằng Flash sau không mất gì. |
| 2026-12-02 | P7b | Ba chế độ dùng CHUNG một system prompt trung lập (`run_eval.SYSTEM_PROMPT`), KHÔNG dùng prompt P6 (vốn mô tả định dạng riêng của ours: cột Dòng, phần Cấu trúc). Prompt yêu cầu dòng cuối `ĐÁP ÁN: <giá trị>` (số không phân cách, dấu chấm thập phân, % cho tỉ lệ, ngày ISO, danh sách ngăn bằng `;`). ours gọi `pipeline.convert` + `ai.build_context` (ngân sách 30000) thay vì `ask()`. | Đúng yêu cầu "cùng prompt, chỉ khác dữ liệu"; `ask()` đổi lỗi 429 thành AIError nên không tự thử lại được. |
| 2026-12-02 | P7b | `temperature=0` gửi kèm `allowed_openai_params=["temperature"]`: LiteLLM 1.111 chặn tham số này với Gemini 3.x (UnsupportedParamsError) dù API vẫn nhận (chỉ cảnh báo deprecated). | Giữ đúng yêu cầu nhiệt độ 0. |
| 2026-12-02 | P7b | Chấm: number/percent theo tolerance; chuỗi số parse cả kiểu VN và Anh, số mơ hồ "1.500"/"1,500" thử cả 2 cách hiểu (đúng nếu một cách khớp); percent không có dấu % thì nhận thêm x×100 (0.853 = 85.3%); date nhận ISO và dd/mm/yyyy; text/list bỏ dấu + chữ thường + bỏ dấu câu, list so như tập hợp; không khớp thì LLM chấm (cùng model, JSON `correct`/`reason`, có cache). "KHÔNG ĐỦ DỮ LIỆU" chấm sai bằng luật. | Dev: 393 lượt gọi cho 336 câu trả lời → chỉ ~57 lượt cần LLM chấm. |
| 2026-12-02 | P7b | Khóa cache = PROMPT_VERSION + model + chế độ + file + câu hỏi + hash dữ liệu gửi đi (bỏ dòng `updated:` của front matter); cache lưu `eval/cache/<2 ký tự>/<sha256>.json` (đã có trong .gitignore). Thêm hash dữ liệu so với yêu cầu gốc. | Sửa thuật toán ours thì tự gọi lại câu bị đổi ngữ cảnh, không dùng câu trả lời cũ; `updated:` đổi mỗi lần chạy nên phải bỏ (nếu không cache ours không bao giờ trúng). |
| 2026-12-02 | P7b | Giới hạn tốc độ dùng chung các luồng (`--rpm`, mặc định 10; dev chạy `--rpm 15 --workers 3` ≈ 50 phút); thử lại 429/503/timeout/lỗi kết nối tối đa 8 lần theo `retryDelay` của API hoặc 5 s × 2^n (≤120 s); 429 "PerDay" thì dừng, ghi phần đã có, mã thoát 2. Kết quả gộp vào CSV theo (id, mode); dòng lỗi không ghi đè dòng đã chấm. | Dev gặp 59 lần 429/503, đều tự qua, 0 câu lỗi. |
| 2026-12-02 | P7b | Notebook `eval/analysis.ipynb` sinh một lần bằng script (nbformat), sau đó là file của dự án; tự lấy file kết quả mới nhất trong `results/` (bỏ file bắt đầu `_`), SPLIT="test", chưa có test thì tạm dùng dev và in cảnh báo. Biểu đồ lưu `results/chart_<file>_<split>_{layout,category}.png`; bảng màu 3 chế độ đã kiểm tra mù màu, số ghi trên cột. | Kết quả chính luôn lấy từ test; chạy lại bằng nbconvert. |
| 2026-12-02 | P7b | Sửa P6 (người dùng đồng ý): `build_context` thử Markdown KHÔNG giới hạn dòng trước; vượt ngân sách thì mỗi bảng khớp thử lần lượt đủ dòng → dòng liên quan (+ dòng tổng + thống kê) → bản rút gọn max_rows. Dòng liên quan: `filter_rows` (cột chữ ≤50 giá trị khác nhau, giá trị nêu nguyên cụm trong câu hỏi, bỏ giá trị chiếm >50% dòng; khác cột AND, cùng cột OR), không có thì `exact_cell_rows` (ô ≥2 từ, xuất hiện ≤5 dòng, nêu nguyên cụm: tên/mã) + `row_scores` IDF (bỏ từ khóa khớp tên cột, khớp trong từng ô, không chấm dòng tổng; giữ ≥50% điểm cao nhất); quá nhiều dòng thì tìm nhị phân số dòng điểm cao nhất vừa ngân sách. Từ khóa bỏ số có dấu phân cách ("7.860.000"). `--max-rows` của `ask` chỉ còn tác dụng khi vượt ngân sách. | Dev: ours 75,0% → 83,0%, nhóm large 8,3% → 41,7%; token vào TB 5.891 (baseline ~26 nghìn). 9 test mới. |
| 2026-12-02 | P7b | Sửa P6: `ask` gửi `allowed_openai_params=["temperature"]`; model mẫu gemini/gemini-3.5-flash-lite. | `excel2md ask` lỗi UnsupportedParamsError với Gemini 3.x; gemini-2.5-flash không còn cho key mới. |
| 2026-12-02 | P7b | Hết hạn mức ngày: `run()` bỏ qua future đã hủy (trước đó `CancelledError` làm thoát mà không ghi CSV); kết quả dở dang ghi lại bằng `--offline`. | Lần chạy test đầu dừng ở 444/720 lượt; cache giữ toàn bộ phần đã chạy. |
| 2026-12-01 | P7a bổ sung | Thêm 8 file (61–68) ở CUỐI kế hoạch, 4 đặc điểm mới × 2 file: `side_note`, `merged_data`, `xls` (Excel `SaveAs` FileFormat=56; verify đọc bằng xlrd), `hidden_conflict` (sheet ẩn bản cũ, ~60% dòng lệch 5–20%). Đã kiểm tra 60 file cũ giữ nguyên nội dung. Bảng xoay ngang KHÔNG thêm (giai đoạn 1 không hỗ trợ). | Đo được 2 kế hoạch "chờ P7a" của P5 (data_merges, mô tả cạnh bảng), chức năng đọc .xls và việc bỏ sheet ẩn. |
| 2026-12-01 | P7a bổ sung | Mỗi file multi_sheet có đúng 3 câu cross_sheet (`CROSS_PER_FILE`, file đó có 5–6 câu) → 24 câu. Mỗi file vn_formats/csv có câu đầu "focus" bắt buộc hỏi vào cột phần trăm, ngày hoặc tiền (`make_focus`); category ghi theo loại câu thực tế. answer_type: percent 9, date 7 (trước 4 và 1). | Đủ câu để kết luận theo loại cross_sheet; kiểm tra đúng phần chuẩn hóa số/ngày kiểu VN của P4. |
| 2026-12-01 | P7a | Ngoài `questions.yaml`/`manifest.csv` còn ghi `dataset/truth/<file>.json` (dữ liệu gốc, vị trí từng ô, dòng cộng, evidence của từng câu) cho `verify.py` và `sample_for_review.py`. Thêm cột `n_questions`, `details` (số tầng tiêu đề, số bảng/hướng, mã hóa, danh sách sheet) vào manifest. | Người dùng đã đồng ý; truth chỉ dùng để chấm/kiểm tra, không đưa cho hệ thống. |
| 2026-12-01 | P7a | Tái lập: seed cố định theo file (`BASE_SEED + i`), thời gian trong docProps cố định. Đã kiểm tra chạy 2 lần: questions.yaml, manifest, truth, CSV giống từng byte; xlsx giống nội dung ô + ô gộp + trạng thái sheet (byte xlsx khác do Excel ghi thời gian lưu). | Chạy lại ra đúng kết quả cũ như yêu cầu. |
| 2026-12-03 | P7c (P2) | Nối mảnh bảng (`detect/stitch.py`): ngang qua ≤1 cột trống khi ≥80% dòng trùng; dọc qua ≤2 dòng trống khi hồ sơ kiểu cột (5 dòng) khớp ≥80% và mảnh dưới không có dòng tiêu đề riêng | Lượt 1 thua rõ ở noise (70,6%) vì bảng bị cắt rời; chỉ 12 file noise đổi vùng, golden/fixture không đổi |
| 2026-12-03 | P7c (P4) | Dòng "Cộng/Tổng <tên nhóm>" + các ô còn lại là số/trống là dòng tổng | .xls/CSV không có công thức SUM để nhận dòng tổng nhóm; đối chiếu truth 66/66, 0 thừa |
| 2026-12-03 | P7c (P6) | Thêm công cụ `query_table` (truy vấn JSON: lọc, nhóm, tổng/đếm/TB/min/max/trung vị, sắp xếp, giới hạn) chạy trên CleanTable; KHÔNG cho AI chạy code tùy ý | Lỗi còn lại chủ yếu là model tính/lọc sai; truy vấn khai báo an toàn, kiểm tra được; người dùng duyệt đổi phạm vi |
| 2026-12-03 | P7b/P7c | Khóa cache của 3 chế độ cũ giữ đúng dạng P7b; ours_tools thêm TOOLS_VERSION | Tránh gọi lại hàng trăm lượt khi chỉ thêm chế độ mới |
| 2026-12-07 | P7d | "ExcelMind + truy vấn" (`ask(tools=True)`) là phương pháp chính để đánh giá dự án; ExcelMind không công cụ là thí nghiệm bóc tách | Duy nhất vượt baseline có ý nghĩa; người dùng duyệt |
| 2026-12-07 | P7d (P6) | Có công cụ thì dùng ngữ cảnh gọn `build_tool_context` (Cấu trúc + 5 dòng mẫu + dòng nêu đích danh + dòng tổng + giá trị cột phân loại; bảng ≤10 dòng gửi đủ), không cần ngân sách token | Dữ liệu đã đọc được qua query_table; token TB giảm ~1/3, file large ~1/5 so với ngữ cảnh đủ |
| 2026-12-07 | P7d (eval) | Đối chứng `raw_csv_tools`: cùng vòng lặp + cùng `run_query`, bảng pandas đọc thô (header_row do AI chọn, kiểu theo dtype) | Đo riêng đóng góp của P2–P4 khi cả hai cùng có công cụ; không để đối chứng yếu giả tạo (cho chọn dòng tiêu đề, sniff dấu phân cách CSV) |
| 2026-12-07 | P7d (P3) | Dòng nhóm ("I. Khối …": 1 ô chữ gộp ngang ≥80% hoặc đánh số I./A), cần ≥2 dòng) -> cột "Nhóm" ở đầu bảng, source_col 0 | Trước đó dòng nhóm đầu bị tính là tầng tiêu đề và thông tin nhóm mất; chỉ 2 file merged_data đổi |
| 2026-12-07 | P7d (eval) | Phản hồi rỗng sau khi dùng hết MAX_TOOL_ROUNDS lượt công cụ là kết quả cuối (không gọi lại) | Là thất bại thật của phương pháp; gọi lại = cho thêm lượt làm lại và tốn hạn mức |
| 2026-12-07 | P7d (CLI) | CLI `excel2md ask` vẫn mặc định `--no-tools` | Bật mặc định phải sửa 2 test streaming cũ (cần hỏi); chat của extension nên bật công cụ |
| 2026-12-07 | P8 | Máy chủ tự viết bằng thư viện chuẩn: khung Content-Length như LSP, mỗi request một luồng daemon (không dùng pool), ghi stdout qua khóa; `Server` tách khỏi stdio (nhận hàm write) để test trong tiến trình | Không thêm thư viện; ask dài không chặn ping/convert; luồng daemon để `exit` thoát ngay dù đang chờ model |
| 2026-12-07 | P8 | Khi `serve` khởi động: `os.dup` giữ fd stdout cho giao thức rồi `dup2` stderr vào fd 1, `sys.stdout = sys.stderr` | Thư viện (kể cả mã C) lỡ print cũng không làm hỏng luồng tin nhắn; test subprocess kiểm tra stdout chỉ có khung tin nhắn |
| 2026-12-07 | P8 | Hủy: `$/cancelRequest` trả NGAY lỗi -32800 (mã LSP RequestCancelled), đặt cờ; luồng dừng ở điểm kiểm tra (callback sau mỗi lần gọi công cụ, mỗi đoạn stream, trước/sau các bước), kết quả và notification muộn bị bỏ; mỗi request chỉ trả lời đúng 1 lần | Không cắt ngang được lời gọi HTTP của LiteLLM; giao diện phản hồi ngay |
| 2026-12-07 | P8 (P6) | Sửa code P6 (đã báo, người dùng đồng ý): thêm tham số tùy chọn `on_tool_call` cho `ask()` và `run_tool_loop()` (mặc định None, hành vi cũ không đổi) | Cần để gửi `ask/progress` và kiểm tra hủy giữa các lượt gọi công cụ |
| 2026-12-07 | P8 | Mã lỗi riêng: -32001 không tìm thấy file, -32002 ReaderError, -32003 AIError, -32004 đang tắt, -32005 không ghi được .md, -32800 đã hủy; lỗi khác -32603 chỉ ghi tên lớp lỗi | Thông báo tiếng Việt hiển thị thẳng; không lộ traceback/nội dung lỗi gốc (có thể chứa key) |
| 2026-12-07 | P8 | Cache theo (đường dẫn tuyệt đối, mtime_ns, kích thước), tối đa 16 file (LRU), khóa riêng từng file; Document theo tùy chọn ảnh hưởng xử lý (include_formulas, include_hidden, min_blank_rows), dùng chung Workbook | Đổi max_rows hay gọi get_sheet_grid không đọc lại file |
| 2026-12-07 | P8 | `ask` mặc định `tools=true`; `tool_calls`/`ask/progress` gửi kết quả rút gọn (danh sách > 5 phần tử cắt, thêm `n_rows`/`n_groups`/`n_source_rows`) | Phương pháp chính P7d; tin nhắn gọn cho giao diện |
| 2026-12-07 | P8 | `get_sheet_grid`: ô thưa (chỉ ô có dữ liệu) kèm `text` hiển thị gần đúng kiểu VN (`1.234.567,50`, `12,5%`, dd/mm/yyyy), ô gộp, vùng P2 trên cả sheet, danh sách sheet (kể cả ẩn) | Đủ cho webview P11a vẽ lưới và tô vùng bảng; không mô phỏng đủ mã định dạng Excel |
| 2026-12-07 | P9 (P5/P8) | Thêm `core/src/excel2md/__main__.py` (gọi `cli.run()`) để chạy `python -m excel2md serve` (đã báo, người dùng đồng ý) | Lệnh thống nhất cho mọi cách tìm Python (venv, py, python); không cần biết đường dẫn script `excel2md.exe` |
| 2026-12-07 | P9 | Khung extension tự viết (không yo): esbuild đóng gói `dist/extension.js`; test biên dịch bằng tsc ra `out/` rồi chạy bằng @vscode/test-cli trên VS Code stable tải về `.vscode-test/` (không dùng VS Code đang mở) | Build nhanh, 1 file; chạy test khi VS Code của người dùng đang mở không bị xung đột |
| 2026-12-07 | P9 | engines.vscode `^1.105.0`, @types/vscode `~1.105.0` (máy đang dùng 1.123) | Hai phiên bản phải khớp; không dùng API quá mới để chạy được trên VS Code/code-server cũ hơn |
| 2026-12-07 | P9 | Thứ tự tìm máy chủ: pythonPath (có thì chỉ dùng nó) -> core/.venv -> `uv run --project core` -> py/python/python3; thư mục gốc gồm workspace và thư mục cha của extension; mỗi cách xác nhận bằng `ping`, lỗi thì thử cách sau; cwd = core/ | Người dùng đã đặt pythonPath thì muốn đúng Python đó, không âm thầm dùng cái khác; Python trên PATH có thể là stub Microsoft Store hoặc chưa cài excel2md nên phải ping mới biết |
| 2026-12-07 | P9 | Tự khởi động lại tối đa 3 lần liên tiếp (chờ 0,5 s × n), đếm lại sau 60 s chạy ổn; quá thì trạng thái lỗi + thông báo có nút "Khởi động lại". Tắt: shutdown 2 s -> exit -> chờ thoát 2 s -> kill | Tránh vòng lặp khởi động vô hạn khi lõi hỏng; tổng ≤ 4 s, trong giới hạn thời gian deactivate của VS Code |
| 2026-12-07 | P9 | API key: SecretStorage theo nhà cung cấp (`excelmind.apiKey.<provider>`), bảng nhà cung cấp -> biến môi trường ở MỘT chỗ (`apiKeys.ts`); khi spawn chỉ truyền key của nhà cung cấp theo cài đặt `model` (trống = gemini); chưa lưu key thì không đặt biến để máy chủ vẫn đọc `.env`. Nhật ký chỉ ghi tên nhà cung cấp, không ghi env/key | Đúng yêu cầu bảo mật; người đang dùng `.env` (như máy phát triển) không bị đè bằng biến rỗng |
| 2026-12-07 | P9 | Kích hoạt `onStartupFinished` nhưng máy chủ chỉ chạy khi cần lần đầu; thêm lệnh `excelmind.showOutput`, `excelmind.restartServer`; convert hỗ trợ chọn nhiều file (nhiều file thì không mở preview) | Thanh trạng thái hiện ngay từ đầu mà không tốn tài nguyên Python |
| 2026-12-08 | P10 | Gói mới `incremental/`: hash sha256 từng sheet trên (tên, ẩn, ô đã sắp: kiểu + giá trị dạng chữ + công thức + định dạng số, ô gộp); trạng thái trên đĩa `.excel2md/<tên file gốc>.cache.json` đặt cạnh file .md (phiên bản, tùy chọn, hash, bản chụp ô địa chỉ -> chữ, số dòng dữ liệu từng bảng không tính dòng tổng), ghi file tạm rồi `os.replace` | Hash không phụ thuộc thứ tự lưu ô; tên file theo file GỐC (có đuôi) để a.xlsx và a.csv không đè nhau; Document không lưu xuống đĩa theo yêu cầu |
| 2026-12-08 | P10 (P5, P8) | Sửa P5 (đã báo, người dùng đồng ý): `build_document(wb, options, reuse=None)` nhận SheetDoc dùng lại. Sửa P8: `DocumentCache` tính hash khi đọc, file đổi thì giữ Document cũ (không giữ Workbook) để dùng lại sheet cùng hash; thêm `load()` trả `CacheResult` (document, cached, workbook, hashes, rebuilt) | Cập nhật từng phần cho MỌI method (cả `ask`), không chỉ convert; cảnh báo của Document vẫn tính lại đầy đủ |
| 2026-12-08 | P10 | MỌI lần `convert` ghi file trạng thái (làm mốc); chỉ `incremental` mới so sánh, ghi nhật ký, gửi `document/changed`. Mốc khác phiên bản excel2md hoặc khác tùy chọn: `baseline` = version/options, xử lý lại toàn bộ, `has_changes` = true, không so từng sheet. Nhật ký chỉ thêm mục khi có thay đổi hoặc lần đầu | Người dùng chuyển tay rồi mới bật theo dõi vẫn có mốc; số dòng giữa hai phiên bản có thể lệch do heuristic đổi, so sẽ báo sai |
| 2026-12-08 | P10 | Bảng giữa hai lần ghép theo THỨ TỰ trên sheet; `cells_changed` chỉ đếm ô có giá trị dạng chữ khác (gồm ô mới/xóa trắng); đổi chỉ định dạng/công thức thì ghi "đổi định dạng hoặc công thức". Dòng tóm tắt dạng "Sheet Doanh thu, thêm 3 dòng, 9 ô đổi giá trị" | Đơn giản, đủ cho thông báo; dùng chung cho nhật ký, thông báo VS Code và chat |
| 2026-12-08 | P10 (TS) | `WatchManager`: mỗi thư mục một watcher `RelativePattern(Uri thư mục, "*")` (lọc theo danh sách), bỏ qua sự kiện xóa; debounce 1,5 s theo file; thử lại 3 lần (1/2/4 s) chỉ với -32002 (khóa/ghi dở) và -32001 (đang đổi tên); đang đồng bộ thì đánh dấu chạy lại một lần sau khi xong; danh sách `{path, lastSync}` trong workspaceState, khôi phục chỉ đồng bộ file có mtime > lastSync (không khởi động Python nếu không cần). Tách `buildConvertParams` khỏi convert.ts (sửa P9, đã báo) | Một watcher/thư mục khi theo dõi nhiều file cùng chỗ; không bỏ sót lần lưu trong lúc đang xử lý; mở VS Code không tốn tài nguyên khi file không đổi |
| 2026-12-08 | P11a | Webview là gói npm riêng `extension/webview/` (React 19 + Vite 8 + TS 7), MỘT cấu hình Vite nhiều đầu vào (preview, chat) ra tên file cố định `dist/<trang>.js|.css` + `dist/chunks/`; extension tự sinh HTML (không dùng HTML của Vite) với CSP `default-src 'none'`, script `'nonce-…'` + `webview.cspSource`, style/font chỉ `cspSource` | Sinh HTML ở extension mới gắn được nonce mới mỗi lần và URI webview; chunk React dùng chung được import tương đối nên script-src phải có cspSource (nonce không truyền sang module import) — vẫn chỉ là file của chính extension |
| 2026-12-08 | P11a | Kiểu message (`src/preview/messages.ts`) và kiểu RPC (`protocol.ts`) đặt ở extension, webview import type-only (tsconfig webview include 2 file đó) | Một nguồn duy nhất cho giao thức hai phía, không cần gói dùng chung |
| 2026-12-08 | P11a (P8) | Sửa P8 (đã báo, người dùng đồng ý): `get_sheet_grid` thêm `start_row` (mặc định 1, tương thích ngược), trả `start_row`; `merged` là ô gộp GIAO với cửa sổ (trước: góc nằm trong giới hạn); ô góc của ô gộp bắt đầu phía trên cửa sổ luôn có trong `cells`; `truncated` tính cả `start_row` > 1 | Tải đoạn chứa dòng cần reveal; ô gộp cắt ngang ranh giới đoạn vẫn hiện đúng giá trị |
| 2026-12-08 | P11a (P9) | Sửa P9 (đã báo, người dùng đồng ý): `PythonServer.onNotification(method, handler)`; mỗi kết nối mới đăng ký một handler `*` chuyển tiếp tới danh sách handler, nên handler sống qua các lần khởi động lại | Panel (và chat P11b) nghe `document/changed` mà không phải đăng ký lại |
| 2026-12-08 | P11a | Lưới tải theo đoạn 500 dòng × 50 cột, render đủ ô (kể cả ô trống) bằng `<table>` có colspan/rowspan, không ảo hóa; reveal: dòng trong đoạn đang hiện thì chỉ cuộn + tô sáng, ngoài đoạn thì tải đoạn bắt đầu tại `max(1, row − 100)`; webview bỏ phản hồi cũ theo id request; sheet không còn (-32602) thì quay về sheet đầu kèm thông báo | Đúng giới hạn 500 dòng của yêu cầu; dòng cần xem có ngữ cảnh phía trên; đổi sheet/đoạn nhanh không bị phản hồi chậm ghi đè |
| 2026-12-08 | P11a | So file bằng `fileKey` = realpath native + pathKey | Máy chủ gửi `document/changed` với `Path.resolve()` (Windows mở rộng tên 8.3 như `LUONGV~1`); so chuỗi đường dẫn thì không làm mới (phát hiện nhờ test) |
| 2026-12-08 | P11a | Lệnh Xem trước tạo .md rồi `markdown.showPreviewToSide`: file đang theo dõi thì đồng bộ qua `WatchManager.sync()` (convert incremental), file khác gọi `convert` thường (cài đặt hiện tại, cache máy chủ); `reveal` mở panel cho file khác thì KHÔNG mở Markdown | Convert thường ghi đè mốc so sánh nên thay đổi chưa kịp đồng bộ (sửa khi VS Code tắt, hoặc trong 1,5 s debounce) bị mất khỏi nhật ký/thông báo; `sync()` đã xử lý chạy chồng. Đã kiểm chứng test hồi quy fail với cách cũ. Dẫn nguồn từ chat chỉ cần lưới |
| 2026-12-08 | P11a | Test webview bằng `node --test` (Node 26 chạy .ts trực tiếp, import có đuôi `.ts`); file test bị loại khỏi `tsc` của webview (không cài @types/node) | Không thêm thư viện test; logic lưới tách khỏi React nên test thuần được |
| 2026-12-08 | P11b (P6) | Sửa P6 (được phép theo mô tả phân đoạn): `ask(..., history=None)` và `build_messages(context, question, history)`; lượt trước thành cặp user/assistant CHỈ phần chữ, dữ liệu chỉ gửi kèm câu hỏi cuối; tối đa 10 lượt, câu trả lời cũ cắt 4000 ký tự; có history thì system prompt thêm `HISTORY_NOTE` (số liệu phải lấy lại từ dữ liệu/công cụ). Không history: messages giống hệt trước (có test) | Không gửi lại ngữ cảnh mỗi lượt (tốn token); chặn AI chép số cũ khi dữ liệu đã cập nhật |
| 2026-12-08 | P11b (P6, P8) | Sửa P6/P8 (đã báo, người dùng đồng ý): `AIError.kind` ("auth" cho AuthenticationError/PermissionDeniedError hoặc lỗi nhắc "API key not valid"/"missing api key" — Gemini báo key sai bằng 400); máy chủ trả -32003 kèm `data.kind`; method mới `ai_status` (model, `has_key` true/false/null theo `litellm.validate_environment`, tên biến thiếu, không trả key) | Giao diện nhận lỗi xác thực bằng mã thay vì so chữ; extension không đọc được `.env` của máy chủ nên phải hỏi máy chủ |
| 2026-12-08 | P11b | `has_key` = false CHỈ khi thiếu biến `*_API_KEY`; thiếu cấu hình khác (OLLAMA_API_BASE, VERTEXAI_PROJECT) hoặc lỗi = null; extension chỉ hiện dải "Đặt API key" khi false VÀ nhà cung cấp có trong `PROVIDER_KEY_ENV`, và không gọi `ai_status` nếu SecretStorage đã có key. Lỗi auth khi hỏi luôn hiện nút | Coi ai_status là gợi ý không chặn (rủi ro báo nhầm với Vertex/Azure — người dùng duyệt); lỗi auth thật là nguồn quyết định |
| 2026-12-08 | P11b | `ChatSession` tách khỏi view, nhận interface `RpcClient` (request + onNotification) để test bằng client giả; chỉ một ask mỗi lúc; id request lấy từ notification ĐẦU TIÊN sau khi gửi (vscode-jsonrpc không lộ id), notification id khác bị bỏ | Không phải sửa `PythonServer` (P9); chat là nơi duy nhất gọi ask |
| 2026-12-08 | P11b | Dừng: hủy CancellationToken (`$/cancelRequest`) VÀ báo webview "Đã dừng" ngay, kết quả/notification muộn bị bỏ | Không phụ thuộc máy chủ phản hồi (máy chủ treo/chết vẫn dừng được); lượt tiếp theo hỏi được ngay |
| 2026-12-08 | P11b | Hội thoại lưu ở webview bằng getState/setState (không `retainContextWhenHidden`); extension xếp hàng message khi view ẩn/chưa `ready`, sau `ready` gửi `active` để webview đánh dấu lượt "pending" không còn chạy là "Bị gián đoạn" | Đúng yêu cầu, tiết kiệm bộ nhớ khi ẩn; lượt đang chạy khi ẩn vẫn nhận đủ kết quả lúc hiện lại |
| 2026-12-08 | P11b | History = 3 lượt ĐÃ TRẢ LỜI xong gần nhất của CÙNG file (bỏ lượt lỗi/dừng, lượt của file khác) | Đổi file giữa chừng không làm AI hiểu nhầm ngữ cảnh |
| 2026-12-08 | P11b | Liên kết nguồn: plugin markdown-it (core rule sau `text_join`) tách "(Sheet X, [các] dòng 5, 7-9 và 12; Sheet Y, dòng 3)" thành `<a class="src-link" data-sheet data-row>` (khoảng 5-9 mở dòng 5); bỏ qua chữ trong code/liên kết; nội dung ngoặc không đúng dạng thì giữ nguyên. Nguồn trong "Cách tính" lấy từ `source_rows` hoặc cột "Dòng" của `rows`, sheet từ trường `table` ("Sheet X / vùng …") | Thuộc tính do renderer markdown-it thoát nên an toàn với `html: false`; không phải hậu xử lý HTML |
| 2026-12-08 | P11b (P9) | Sửa đăng ký lệnh ở `extension.ts` (P9, đã báo): convert 1 file / Xem trước / Đặt API key gọi thêm `chat.noteFile` / `chat.checkApiKey`. File mặc định: tab Excel đang mở (theo dõi `tabGroups.onDidChangeTabs`) hoặc file vừa chuyển/xem trước; không đổi file khi đang chạy ask | Đúng yêu cầu "mặc định là file đang mở hoặc vừa chuyển đổi" mà không sửa logic convert/preview |
| 2026-12-08 | P11b bổ sung | Hội thoại lưu bền ở `workspaceState` (`excelmind.chatHistory`, ≤ 50 lượt): webview gửi `persist` (chờ 0,5 s), extension gửi `restore` khi `ready`, webview chỉ khôi phục khi state của nó trống; Xóa hội thoại xóa luôn bản lưu. Extension chỉ lưu/đọc mảng, không phân tích nội dung (webview kiểm tra bằng `restoreState`) | `getState` của WebviewView không chắc còn sau tải lại cửa sổ/mở lại VS Code; mỗi workspace một hội thoại. Dữ liệu trích trong câu trả lời nằm trong bộ nhớ VS Code trên máy (không vào git) — người dùng duyệt |
| 2026-12-08 | P11b bổ sung | Liên kết nguồn nhận thêm: "Sheet X: dòng 5", tên sheet có ngoặc một tầng ("Lương (T11)"), nguồn nằm trong ngoặc khác, in đậm/nghiêng trong ngoặc nguồn (`prepareSourceMarkup` bỏ `*`, `__` trước khi render; "_" đơn giữ vì có trong tên sheet; ngoặc có code giữ nguyên). KHÔNG nhận "dòng 5" đứng riêng | Mở rộng vừa đủ các biến thể hay gặp; nới rộng hơn dễ biến nhầm số thường thành liên kết |
| 2026-12-08 | P12 | Cài đặt cho người dùng: wheel lõi + `uv tool install` (lệnh `excel2md.exe` trên PATH) và `.vsix` đóng gói `--no-dependencies`; extension tìm `excel2md serve` trên PATH ngay SAU `core/.venv` (trước `uv run`, `py`) | Máy người dùng không cần mã nguồn/Python hệ thống; uv tự tải Python 3.12; venv của repo vẫn được ưu tiên khi phát triển. vscode-jsonrpc đã được esbuild gộp nên gói không cần node_modules. Đã thử cài sạch (uv tool dir + VS Code user-data/extensions tạm, workspace không có core/): ping 0.1.0, convert chạy, lệnh là `…\bin\excel2md.exe serve` |
| 2026-12-08 | P12 | `excelmind.model` mặc định `gemini/gemini-3.5-flash-lite` (trước: trống) | Máy mới không có `.env` thì câu hỏi đầu báo "Chưa chọn model AI"; đồng thời lệnh Đặt API key luôn biết nhà cung cấp. Trên máy phát triển, giá trị này ghi đè `EXCEL2MD_MODEL` cũ (gemini-2.5-flash, đã bị khóa) của `core/.env` |
| 2026-12-08 | P12 (P8) | `convert` không ghi đè file `.md` đã có mà không do excel2md tạo (dòng đầu `---` và front matter có `source:`); trả -32005 kèm `data.path` (sửa P8, người dùng đồng ý) | An toàn dữ liệu: `bao_cao.md` tự viết cạnh `bao_cao.xlsx` từng bị ghi đè không hỏi. Không ảnh hưởng kết quả đánh giá. CLI `excel2md convert` (P5) chưa áp luật này |
| 2026-12-08 | P12 (P10) | `save_state` tạo `.excel2md/.gitignore` (`*`) nếu chưa có; không ghi đè file người dùng đã sửa | File trạng thái chép giá trị ô; repo của người dùng không có .gitignore của ExcelMind vẫn không lỡ commit |
| 2026-12-08 | P12 (P10) | `WatchManager.restore()` bỏ file theo dõi đã bị xóa (chỉ khi `ENOENT`, lỗi khác như ổ mạng chưa nối thì giữ) và lưu lại danh sách | Thanh trạng thái đếm đúng khi demo; không mất file trên ổ mạng tạm ngắt |
| 2026-12-08 | P12 | `npm run lint` = `eslint src webview/src` (cùng cấu hình, không tắt luật); `vscode:prepublish` = `build:prod` (esbuild `--production`); thêm `repository`, `bugs`, `keywords`, LICENSE MIT (extension/ và gốc repo), `extension/README.md` (link tài liệu dạng URL GitHub tuyệt đối vì vsce đổi link tương đối) | Đủ điều kiện `vsce package` không cảnh báo; webview đã sạch lint ngay khi mở rộng |
| 2026-12-07 | P9 | Thêm `.vscode/launch.json` + `tasks.json` ở thư mục gốc repo (ngoài `extension/.vscode`) với problem matcher viết sẵn (không cần extension esbuild-problem-matchers) | Người dùng mở thư mục gốc repo vẫn bấm F5 được |

## Lỗi và hạn chế còn tồn
- Các file .xlsx do openpyxl sinh KHÔNG có giá trị cache cho ô công thức (totals.xlsx 7 ô, admin_form.xlsx cột Thành tiền 6 ô). P1 đã đánh dấu `value_missing=True` và cảnh báo, nhưng CHƯA tự tính lại giá trị. Đường "có cache" chỉ được test bằng file giả lập (chèn `<v>` vào XML).
- Chưa có file .xls mẫu (openpyxl không ghi được .xls); fixtures/real/ đang trống. `test_xls_files_readable` đang bị skip. `xls_reader` mới được thử tay bằng file tạo bằng xlwt (chạy tạm qua `uv run --with xlwt`, không thêm vào dependencies): ô gộp, sheet ẩn, ngày, định dạng đều đúng.
- .xls: xlrd 2.x không đọc được công thức. Ô công thức không có giá trị cache (file do xlwt sinh) bị bỏ qua hoàn toàn; file lưu bằng Excel thì luôn có cache nên không ảnh hưởng.
- `xlsx_reader` dựa vào `Worksheet._cells` (API nội bộ openpyxl 3.1.5). Nâng cấp openpyxl thì chạy lại test_reader.
- Phát hiện mật khẩu dựa vào tên stream trong file OLE, chưa thử với file có mật khẩu thật (test dùng file giả lập). File .xls có mật khẩu dựa vào thông báo "encrypted" của xlrd.
- Chưa hỗ trợ: .ods, .xlsb, chartsheet (bỏ qua và cảnh báo), ô có rich text (openpyxl trả chuỗi thường nên mất định dạng chữ, không ảnh hưởng nội dung), comment, hyperlink, bảng Excel (ListObject) và named range.
- CSV: chưa đoán dấu `|` và chưa xử lý file chứa nhiều bảng hay dòng tiêu đề lệch số cột (dòng lệch vẫn được đọc nguyên, đoán dấu phân cách theo mode).
- Mở vn_cp1258.csv trực tiếp bằng Excel (máy ANSI 1252, phân cách mặc định `,`) sẽ bị lỗi font và dồn vào 1 cột. Đây là đúng tình huống thực tế cần mô phỏng, KHÔNG phải lỗi của file mẫu.
- Node vừa cài nên terminal/VS Code đang mở chưa nhận PATH mới: cần mở lại VS Code trước khi dùng `node`/`npm` (vẫn gặp ở P9, xem mục P9).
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
- P5: chưa tự tính công thức thiếu cache (file openpyxl sinh): cột tính toán và dòng tổng in trống (admin_form, totals), thống kê rỗng. Có cảnh báo trong front matter, ghi chú "ô công thức chưa có kết quả tính sẵn" ở bảng Cấu trúc; `--include-formulas` giúp AI thấy công thức. KẾ HOẠCH: không viết bộ tính công thức; ở P7a đảm bảo file đánh giá được lưu qua Excel/LibreOffice (có thể tính lại hàng loạt bằng LibreOffice headless); chỉ làm bộ tính đơn giản (SUM, + − × ÷) nếu file thật vẫn thiếu cache.
- P5: chưa ghi chú ô gộp ngang trong dữ liệu (`data_merges`). KẾ HOẠCH: P7a đã có file đo (layout merged_data); quyết định ở P7b theo kết quả trên dev.
- P5: bảng rút gọn chỉ có thống kê cột số; cột chữ/ngày chưa có (số giá trị khác nhau, ngày nhỏ nhất/lớn nhất). Trung bình làm tròn 4 chữ số. KẾ HOẠCH: xem ở phân tích lỗi P7b.
- P5: bảng rộng (nhiều cột, tên cột dài như three_level_header) làm dòng Markdown rất dài. ĐÃ XỬ LÝ một phần ở P6: vượt ngân sách token thì chỉ gửi dữ liệu bảng liên quan; bản thân dòng dài vẫn giữ nguyên.
- P5: vùng mô tả nằm cạnh bảng (cùng dòng) được xếp theo min_row nên có thể in trước bảng dù nằm bên phải. KẾ HOẠCH: P7a đã có file đo (layout side_note); quyết định ở P7b theo kết quả trên dev.
- P6: chưa thử với model thật (chỉ test bằng LiteLLM giả và thử lỗi kết nối Ollama); chất lượng trả lời, dẫn nguồn và chi phí sẽ đo ở P7b.
- P6: chọn bảng theo từ khóa thuần (không ngữ nghĩa): câu hỏi dùng từ đồng nghĩa/viết tắt ("thu nhập" khi cột là "Lương", "HN" thay "Hà Nội") không khớp; câu hỏi không có từ khóa thì khi vượt ngân sách chỉ gửi Cấu trúc. Từ dừng chọn tay, chưa kiểm trên câu hỏi thật. Bỏ dấu nên "lương"/"lượng" khớp lẫn nhau.
- P6: nếu riêng phần Cấu trúc của mọi bảng đã vượt ngân sách (file rất nhiều bảng/cột) vẫn gửi đủ phần đó, ngữ cảnh có thể lớn hơn ngân sách; chưa cắt bớt mô tả hay cấu trúc.
- P6: đếm token với model không có tokenizer riêng (Gemini, Ollama) LiteLLM dùng tokenizer mặc định (tiktoken) nên chỉ là ước lượng; dựng ngữ cảnh rút gọn gọi `token_counter` nhiều lần (mỗi lần thêm bảng) nên chậm với file rất nhiều bảng.
- P6: ngân sách chỉ tính phần ngữ cảnh, chưa trừ system prompt (~500 token) và câu trả lời; chưa kiểm tra cửa sổ ngữ cảnh của model (lỗi ContextWindowExceeded được báo tiếng Việt).
- P6: mỗi lần hỏi đều chuyển đổi lại file và không nhớ hội thoại (hỏi tiếp theo câu trước); để P8/P11b.
- P7a: bộ dữ liệu là dữ liệu TỔNG HỢP; chưa có file thật (`files/real/` trống, 0 câu `source: real`). Mẫu diễn đạt sinh theo khuôn nên đa dạng ngôn ngữ thấp hơn câu hỏi người dùng thật; nên bổ sung 20–40 câu real trước khi báo cáo cuối.
- P7a: cross_sheet 24 câu, vẫn ít hơn các loại khác (~65 câu). 4 đặc điểm mới chỉ có 2 file/10 câu mỗi loại: đủ để thấy lỗi rõ ràng, CHƯA đủ để kết luận tỉ lệ đúng theo đặc điểm (báo cáo P7b ghi rõ số câu).
- P7a: sinh lại BẮT BUỘC có Excel để giống hệt bản hiện tại (không Excel thì dòng tổng thành số + nhãn formula_no_cache, file xls giữ dạng .xlsx → dữ liệu khác). Excel chạy qua COM nên chỉ chạy được trên Windows; mất ~1 phút. Nên commit cả `eval/dataset/` (~5 MB).
- P7a: file `large` chỉ thuộc bảng điểm/bảng lương; bảng tồn kho, doanh thu, ngân sách, khảo sát tối đa 18–33 dòng do danh sách tên (vật tư, chi nhánh, đơn vị, phường) có hạn. Không ảnh hưởng mục tiêu đo (rút gọn bảng lớn không phụ thuộc lĩnh vực).
- P7a: chưa có bảng xoay ngang (tiêu đề ở cột đầu) — giai đoạn 1 không hỗ trợ. Ô gộp ngang trong dữ liệu mới có dạng dòng nhóm (merged_data); chưa có ô số liệu gộp ngang kiểu "Nghỉ không lương" (đáp án mơ hồ: 0 hay trống).
- P7a: câu "lớn nhất/nhỏ nhất" trên cột có nhiều giá trị gần nhau và câu top-k không xét hòa ngoài phần tử thứ k; danh sách đáp án không xét thứ tự.
- P7b (ĐÃ SỬA, ai/context.py): trước đây bảng > `max_rows` bị rút còn 25 dòng + thống kê và
  `build_context` vẫn coi là "gửi hết", còn "dòng khớp từ khóa" khớp gần mọi dòng (từ một âm tiết
  "nhân", "lê"…) → nhóm large ours 8,3% trên dev. Sau sửa: 41,7% (large dev). Phần còn sai chủ yếu ở
  file noise+large (xem mục dưới).
- P7b (code P2, CHƯA sửa, ƯU TIÊN CAO NHẤT): file `noise` có cột trống/dòng trống chen giữa bảng bị P2
  tách thành nhiều vùng: cột trống C cắt "Mã, Họ tên" khỏi phần còn lại; mỗi dòng trống mở một mảnh
  mới lấy dòng dữ liệu làm tiêu đề ("NV0003", "Nhân sự"); mảnh 1 dòng (22_ton_kho D12:K12) bị coi
  hết là tiêu đề nên MẤT bản ghi. Test: noise ours 70,6% (raw 90,2%, md 92,2%), 15/38 câu ours sai.
  Hướng sửa: gộp vùng TABLE kề nhau cách đúng 1 cột trống/1-2 dòng trống khi số cột/kiểu cột khớp;
  không tách tiêu đề cho mảnh nối tiếp cùng cấu trúc với bảng phía trên.
- P7b: chế độ gửi "dòng liên quan" vẫn kèm bảng Thống kê TOÀN bảng; model có lúc lấy tổng toàn
  bảng thay vì tổng nhóm đã lọc (23_bang_luong-q2). Cân nhắc ghi rõ hơn hoặc bỏ Thống kê khi đã
  lọc theo cột phân loại — chưa làm để tránh chỉnh theo dev.
- P7b: chọn dòng liên quan vẫn là heuristic từ vựng: không hiểu điều kiện số ("lương < 8 triệu"
  không lọc được, chỉ lọc theo giá trị phân loại/tên); câu tổng hợp trên toàn bảng lớn (đếm/trung
  bình mọi dòng) chỉ có Thống kê hoặc phần dòng vừa ngân sách. Giải pháp đúng là truy vấn
  (pandas/SQL) — thuộc giai đoạn 2.
- P7b: các câu ours sai ngoài nhóm large (6/88) là lỗi suy luận của model (chọn top-3 sai dù đã liệt kê đúng số, đếm nhầm, chọn sai cách tính "đơn giá bình quân"), baseline cũng sai phần lớn các câu này → không do biểu diễn. Câu "đơn giá bình quân" (68_ton_kho-q6) mơ hồ (trung bình cộng hay bình quân gia quyền); xem lại mẫu câu ở P7a nếu cần.
- P7b: ĐÃ SỬA `excel2md ask` với Gemini 3.x (thêm `allowed_openai_params`), model mẫu trong `.env.example`, README và thông báo lỗi đổi sang gemini/gemini-3.5-flash-lite; đã thử gọi thật thành công.
- P7b: chỉ đo 1 model (Flash-Lite, yếu hơn Flash); dev mới 112 câu synthetic, nhiều đặc điểm < 15 câu (chỉ để tham khảo); chưa có câu real. Không gian ngữ cảnh lớn: raw_csv/markitdown gửi nguyên file (đến ~210 nghìn ký tự), chưa áp ngân sách cho baseline.
- P7b: chấm number lấy số ĐẦU TIÊN sau "ĐÁP ÁN:"; câu trả lời dạng "từ 5 đến 7" bị chấm theo 5. Số mơ hồ "1.500" chấp nhận cả 1.5 và 1500 (có thể chấm đúng hơi dễ dãi). LLM chấm cùng model được đánh giá (có thể thiên vị nhẹ); `--judge-model` cho phép đổi.

- P7d: query_table chỉ truy vấn MỘT bảng mỗi lần; câu hỏi cần xét mọi bảng của sheet nhiều bảng
  (mỗi quận/phòng một bảng) có thể bị AI gộp sót (2/240 câu test). Hướng sửa: cho truy vấn gộp
  các bảng cùng cấu trúc (ví dụ `tables: "all"`), chỉnh trên dev.
- P7d: chế độ công cụ tốn hơn baseline ở file nhỏ (≥2 lượt gọi, ~1.500–2.000 token cố định mỗi
  lượt cho prompt + mô tả công cụ) và không streaming; có thể rút gọn TOOLS_PROMPT/mô tả công cụ.

- P8: hủy không cắt ngang lời gọi model đang chờ (HTTP); request đã hủy vẫn có thể tốn hết lượt gọi
  đó. `elapsed` của ask không gồm thời gian chờ nạp litellm (câu đầu tiên sau khởi động có thể chờ
  thêm ~10 giây).
- P8: `history` của ask nhận nhưng CHƯA dùng (mỗi câu hỏi độc lập); để P11b. (ĐÃ XỬ LÝ ở P11b.)
- P8: không giới hạn số request chạy song song (mỗi request một luồng); cache chỉ giữ 16 file, không
  tự xóa khi file bị xóa (chỉ đọc lại khi mtime/kích thước đổi). File bị ghi đè mà giữ nguyên
  mtime + kích thước thì dùng bản cũ.
- P8: `text` của `get_sheet_grid` chỉ mô phỏng định dạng số cơ bản (số chữ số thập phân, phân cách
  hàng nghìn, %, ngày); bỏ qua ký hiệu tiền, màu, định dạng điều kiện, định dạng ngày tùy biến.
- P8: header sai (thiếu Content-Length) thì bỏ qua khối header đó; thân tin nhắn đi kèm có thể làm
  lệch khung các tin nhắn sau (vscode-jsonrpc luôn gửi đúng nên không gặp trong thực tế).

- P9: Node đã cài nhưng terminal/VS Code đang mở vẫn chưa nhận PATH (`node` không tìm thấy); khi chạy
  bằng Claude Code phải thêm `C:\Program Files\nodejs` vào PATH. Mở lại VS Code là hết.
- P9: `npm test` tải VS Code stable (~200 MB) vào `extension/.vscode-test/` ở lần đầu (cần mạng); test
  tích hợp cần `core/.venv` đã `uv sync`. Chưa test tự động đường `uv run`, `py/python` và nhánh
  lỗi "không tìm thấy Python" (chỉ test thứ tự chọn lệnh bằng unit test).
- P9: npm cảnh báo `esbuild` có postinstall chưa được duyệt (allowScripts); binary `@esbuild/win32-x64`
  vẫn có nên build chạy bình thường.
- P9: chỉ truyền API key của MỘT nhà cung cấp (theo cài đặt `model`); chat gửi model khác nhà cung
  cấp trong tham số `ask` sẽ thiếu key (trừ khi có trong `.env`). Nhà cung cấp chưa có trong
  `PROVIDER_KEY_ENV` thì lệnh Đặt API key báo dùng `.env`.
- P9: `model` để trống thì lệnh Đặt API key lưu cho gemini, kể cả khi `.env` đặt model khác nhà cung cấp.
- P9: kiểm tra phiên bản so khớp chính xác `EXPECTED_SERVER_VERSION` (`protocol.ts`), phải sửa tay
  khi tăng phiên bản lõi. Tiến trình `uv run` bị kill thì dựa vào uv dừng tiến trình Python con.
- P9: chưa thử bấm tay F5/menu chuột phải trong VS Code thật (chỉ test tự động); chưa có icon, README
  riêng cho extension, chưa đóng gói .vsix (P12). (ĐÃ XỬ LÝ ở P12: README, .vsix; thử tay theo MANUAL_TEST.md.)

- P10: CHƯA thử bằng tay với Excel thật (lưu trong Excel, file trên ổ mạng/OneDrive); test tích hợp mô
  phỏng "lưu" bằng ghi đè file (`fs.copyFile`). Watcher của VS Code có thể không bắn sự kiện trên ổ mạng,
  WSL, hoặc thư mục bị `files.watcherExclude` loại.
- P10: bảng ghép theo thứ tự trên sheet: chèn bảng mới phía trên làm tóm tắt số dòng lệch bảng (báo
  "Bảng 1 thêm…, Bảng 2 bảng mới…"). Đổi tên sheet = xóa + thêm sheet. Đổi phiên bản/tùy chọn thì chỉ
  báo "xử lý lại toàn bộ", không chi tiết.
- P10: file trạng thái chứa BẢN CHÉP toàn bộ giá trị ô dạng chữ (đã có `.excel2md/` trong .gitignore,
  nhưng vẫn là bản sao dữ liệu trên đĩa); file lớn (vài chục nghìn ô) tạo file JSON vài MB. Hash tính
  lại cho mọi sheet mỗi lần đọc (O(số ô), nhỏ so với xử lý).
- P10: Document cũ chỉ ở bộ nhớ máy chủ: khởi động lại máy chủ hoặc file bị đẩy khỏi LRU (16 file) thì
  lần sau xử lý lại toàn bộ (tóm tắt thay đổi vẫn đúng nhờ file trạng thái).
- P10: khôi phục so mtime với lastSync: file bị thay bằng bản có mtime cũ hơn (chép giữ mtime) khi VS Code
  tắt thì không tự đồng bộ (lần lưu tiếp theo vẫn bắt được). File theo dõi bị xóa vẫn nằm trong danh sách.
- P10: chưa có cài đặt cho thời gian debounce/số lần thử lại; không có danh sách "file đang theo dõi" để
  xem/tắt hàng loạt (chỉ lệnh bật/tắt từng file). Notification `document/changed` chưa có ai nghe (P11b).

- P11a: CHƯA xem bằng mắt giao diện trong VS Code thật (màu ở theme sáng/tối/tương phản cao, dropdown,
  cuộn); test tự động chỉ xác nhận webview vẽ xong (message `rendered`), đúng đoạn và đúng dòng tô sáng.
- P11a: không ảo hóa: đoạn 500 × 50 = tới 25.000 ô `<td>`, đổi đoạn/sheet mất vài trăm ms với file rộng.
  Ô dài hơn 40 ký tự bị cắt "…" (tooltip hiện địa chỉ + toàn văn + công thức).
- P11a: chỉ làm mới tự động khi có `document/changed` (file đang được theo dõi, hoặc ai đó gọi convert
  incremental); file không theo dõi mà đổi thì phải bấm "Làm mới". Markdown Preview tự cập nhật khi .md đổi.
- P11a: file KHÔNG theo dõi thì Xem trước gọi `convert` thường (ghi mốc mới) — đúng thiết kế P10 (mọi convert
  ghi mốc). File đang theo dõi đã sửa: đi qua `sync()` incremental nên không mất thay đổi.
- P11a: dòng bị ô gộp dọc từ dòng trên phủ: ô gộp không được tô sáng cùng dòng. Chỉ một panel xem trước tại
  một thời điểm (mở file khác thì thay nội dung). Chữ hiển thị là gần đúng (hạn chế P8).
- P11a: chưa đóng gói thử .vsix: `.vscodeignore` đã loại `webview/src`, `webview/node_modules` và giữ
  `webview/dist` (ĐÃ KIỂM ở P12 bằng `vsce ls`). Clone mới phải `npm install` ở CẢ `extension/` và `extension/webview/`.
- P11a: markdown-it đã cài theo yêu cầu nhưng chưa dùng (dành cho P11b). (ĐÃ DÙNG ở P11b.)

- P11b: CHƯA thử bằng mắt trong VS Code thật và CHƯA hỏi model thật qua khung chat (test chỉ xác nhận khung chat
  nạp xong + logic với client RPC giả; lõi test bằng LiteLLM giả). Cần thử tay: icon Activity Bar ở theme
  sáng/tối, dropdown file, liên kết nguồn mở đúng dòng, Dừng giữa chừng, ẩn/hiện khi đang trả lời.
- P11b: nhận diện request bằng notification đầu tiên: nếu nơi khác cũng gọi `ask` cùng lúc (hiện không có) thì
  tiến trình có thể bị gán nhầm. Chế độ tools=true mà AI trả lời không gọi công cụ thì không có notification
  nào (không sao: kết quả về qua response).
- P11b: liên kết nguồn nhận "(Sheet X, dòng Y)", "(Sheet X: dòng Y)", tên sheet có ngoặc một tầng, in
  đậm/nghiêng trong ngoặc (bổ sung cùng ngày). VẪN không nhận: nguồn không có ngoặc hoặc không có chữ "Sheet"
  ("dòng 5 của sheet X"), tên sheet chứa ";" hoặc ngoặc lồng hai tầng. Sheet nêu sai tên -> panel xem trước báo
  sheet không có và quay về sheet đầu. Mục "Cách tính" luôn có dòng nguồn bấm được (không phụ thuộc cách AI viết).
- P11b: history chỉ gồm phần chữ (không kèm truy vấn/kết quả công cụ của lượt trước) nên câu hỏi nối tiếp
  ("còn phòng B?") phải truy vấn lại; câu trả lời cũ dài bị cắt 4000 ký tự. Ngữ cảnh gọn của lượt mới chọn dòng
  mẫu theo câu hỏi cuối (không xét history).
- P11b: `ai_status` chỉ kiểm có biến môi trường, không kiểm key đúng/sai (key sai lộ ra ở lần hỏi đầu). Model
  không có tiền tố ("gemini-3.5-flash-lite") LiteLLM hiểu là Vertex -> has_key null, không hiện nút.
  Mở khung chat lần đầu sẽ khởi động máy chủ (gọi ai_status) nếu SecretStorage chưa có key.
- P11b: hội thoại lưu ở state webview (ẩn/hiện) và `workspaceState` (tải lại cửa sổ/mở lại VS Code, bổ sung cùng
  ngày), giữ 50 lượt cuối. Test tự động chỉ kiểm lưu/đọc/giới hạn ở extension và `trimItems`; CHƯA thử tay vòng
  đầy đủ "hỏi → Reload Window → hội thoại hiện lại". Mỗi workspace một hội thoại (mở VS Code không có thư mục thì
  workspaceState vẫn dùng chung cho cửa sổ trống). Không có xuất hội thoại ra file. Đổi cấu trúc ChatItem ở bản
  sau: `restoreState` chỉ lọc mục sai `kind`, mục thiếu trường có thể hiển thị lỗi (nên tăng phiên bản khi đổi).
- P11b (chưa làm, chỉ ghi lại): nhận diện request ask bằng notification đầu tiên. Nếu sau này có nơi khác gọi
  ask song song với chat thì sửa: extension gửi kèm mã tự đặt, máy chủ trả lại mã đó trong ask/progress, ask/chunk.
- P11b: câu hỏi mới khi đang trả lời bị chặn (nút Gửi đổi thành Dừng); không xếp hàng câu hỏi.

- P12: docs/MANUAL_TEST.md CHƯA được chạy (chờ người dùng): giao diện ở theme sáng/tối/tương phản cao, chat
  với model thật, liên kết nguồn, Dừng, Reload Window vẫn chỉ được test tự động hoặc chưa test.
- P12: thử cài sạch làm trên CHÍNH máy phát triển (uv tool dir và VS Code user-data/extensions tạm,
  PATH chỉ thêm thư mục bin tạm), chưa thử trên máy Windows mới thật; chưa thử trên VS Code < 1.149
  (engines cho phép từ 1.105). Gói .vsix của lần thử cài có thêm `.gitkeep` (code giống hệt bản cuối).
- P12: bản cài bằng uv tool chạy máy chủ với cwd = thư mục workspace đầu tiên nên `find_dotenv` có thể
  nạp một `.env` không liên quan nằm trong workspace hoặc thư mục cha (không ghi đè biến có sẵn; model đã
  do extension đặt). Không mở thư mục thì cwd là thư mục cha của extension.
- P12: cần đóng HẾT cửa sổ VS Code sau khi `uv tool install` để VS Code nhận PATH mới (đã ghi trong
  INSTALL.md); chưa có nút "chọn file excel2md" tự động.
- P12: chống ghi đè `.md` chỉ ở máy chủ (extension); CLI `excel2md convert` (P5) vẫn ghi đè không hỏi.
  `.md` do excel2md tạo cho file khác cùng tên (a.xlsx và a.csv) vẫn bị ghi đè lẫn nhau khi cùng thư mục.
- P12: .vsix chưa ký, chưa có icon PNG cho Marketplace (chỉ icon SVG của Activity Bar), `private: true`;
  chưa phát hành lên Marketplace/Open VSX (không cần cho giai đoạn 1).
- P12: README.md và extension/README.md còn chỗ trống `<!-- Ảnh chụp … -->` chờ người dùng chèn ảnh.

## Hướng phát triển (lỗi/hạn chế ảnh hưởng kết quả đánh giá: không sửa ở P12)
- query_table truy vấn gộp nhiều bảng cùng cấu trúc (`tables: "all"`) và nhiều sheet (2/240 câu test sai).
- Rút gọn TOOLS_PROMPT/mô tả công cụ để giảm token cố định ở file nhỏ; streaming lượt trả lời cuối.
- Bổ sung 20–40 câu hỏi trên file thật (`source: real`) và đo thêm model mạnh hơn/Ollama.
- P2–P4: hai bảng sát nhau, bảng xoay ngang, tiêu đề nhiều tầng không gộp trong CSV, dòng tổng phụ,
  công thức thiếu cache (bộ tính SUM/+−×÷ đơn giản), số đơn vị "triệu/tỷ", ngày dạng chữ.
- Giai đoạn 2: AI sửa Excel, tự động phân tích, file rất lớn bằng truy vấn, tích hợp extension nhóm khác,
  code-server.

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
- Dùng pipeline (P5): `from excel2md.pipeline import convert`; `from excel2md.export import ConvertOptions, render_markdown`; `render_markdown(convert(path, opts), max_rows=opts.max_rows)`. Thử nhanh: `uv run excel2md convert tests/fixtures/admin_form.xlsx -o <file.md>`.
- P6 (hỏi đáp): ngữ cảnh gửi AI nên là chính chuỗi Markdown của `render_markdown`; câu trả lời dẫn nguồn bằng cột "Dòng" (số dòng Excel) và "# Sheet: …". `excel2md ask` thêm như một `@app.command()` mới trong `cli.py`, logic đặt ở `ai/`. Bảng rút gọn thiếu dòng giữa: cân nhắc tăng max_rows cho hỏi đáp hoặc truy xuất theo bảng.
- P8 (JSON-RPC): server gọi `pipeline.convert` + `render_markdown`; KHÔNG dùng `cli.run()` (nó đổi stdout). Lõi vẫn không print.
- Sửa heuristic P2–P4 làm đổi đầu ra: chạy `uv run pytest` sẽ báo golden khác; xem lại rồi chạy `uv run pytest --update-golden` và kiểm tra `git diff tests/golden`.
- P6 (hỏi đáp): `from excel2md.ai import ask, load_config, AIError, Answer, AnswerStream`; `cfg = load_config(model)`; `ask(doc, q, cfg.model, stream=True, token_budget=cfg.token_budget)`. Chạy thật: chép `core/.env.example` thành `core/.env`, rồi `uv run excel2md ask tests/fixtures/totals.xlsx "Tổng lương cơ bản là bao nhiêu?"`. Chỉnh chọn bảng ở hằng số đầu `ai/context.py` (`HEADER_MATCH_SCORE`, `VALUE_MATCH_SCORE`, `STOPWORDS`).
- P7a/P7b (đánh giá): gọi thẳng `ask(..., stream=False)` để lấy `input_tokens/output_tokens/elapsed`; truyền `count_tokens` nếu cần đếm giống nhau giữa các phương pháp (CSV thô, MarkItDown, ExcelMind); ghi `answer.context.truncated` vào kết quả để phân tích lỗi do rút gọn. Nên cache câu trả lời (eval/cache/) vì gọi model tốn tiền.
- P8 (JSON-RPC): dùng `AnswerStream` để đẩy từng đoạn chữ thành notification; bắt `AIError` thành lỗi JSON-RPC có thông báo tiếng Việt. `import_litellm()` chậm: nên gọi trước (khởi động nền) khi server bật.
- Test có LiteLLM: dùng fixture `fake_litellm` trong `tests/test_ai.py` (thay `sys.modules["litellm"]`), KHÔNG để test gọi model thật.
- P7a (dữ liệu đánh giá), mọi lệnh chạy trong core/: sinh lại `uv run --group eval python ../eval/generator/build.py`; tự kiểm tra `... ../eval/generator/verify.py`; kiểm tra yaml `... ../eval/tools/validate.py`; xem tay `... ../eval/tools/sample_for_review.py -n 20 [--seed S] [--split dev] [--category filter]`. Script eval in tiếng Việt: đặt `PYTHONIOENCODING=utf-8` nếu chạy từ Git Bash (PowerShell/VS Code không cần, script tự `reconfigure`). Ruff cho eval: `uv run ruff check ../eval`.
- P7b (chạy đánh giá): CHỈ chỉnh thuật toán trên split dev (22 file/112 câu), chạy test 1 lần cho kết quả cuối. Đọc câu từ questions.yaml, file ở `eval/dataset/files/<file>`; KHÔNG đưa `truth/` hay `manifest.csv` vào ngữ cảnh AI. Chấm: number/percent `abs(x - answer) <= tolerance` (percent đơn vị %, AI có thể trả "85,3%" → cần parse số kiểu VN), text so sau khi chuẩn hóa (NFC, viết thường, bỏ khoảng trắng thừa; text là tên đầy đủ như "Chi nhánh Cầu Giấy", nhóm như "Miền Bắc"/"K66CA"), list so như tập hợp, date so ISO. Báo kết quả theo category và theo từng đặc điểm layout.
- P7b: P5 có hạn chế "chưa tự tính công thức thiếu cache" — bộ dữ liệu đã qua Excel nên không bị ảnh hưởng; nếu thấy lỗi formula ở P7b thì kiểm tra lại file có nhãn formula_no_cache không.
- Thêm câu file thật: chép vào `eval/dataset/files/real/`, thêm mục `file: real/<tên>`, `source: real`, tự điền `answer` và đặt `verified: true` khi đã kiểm tra (chưa điền thì `answer: null`, `verified: false` → validate chỉ cảnh báo). split của câu real chọn theo file (mọi câu cùng file cùng split). build.py giữ nguyên câu real khi sinh lại.
- Muốn đổi bộ dữ liệu (thêm file/đặc điểm): sửa `PLAN` trong build.py; thêm lĩnh vực: thêm hàm `make_*` vào domains.py + `MAKERS`, `MAX_GROUPS`. Đổi PLAN làm đổi seed/tên file các file phía sau → đáp án P7b cũ không còn dùng được.
- P7b (đánh giá), lệnh trong core/: `uv run --group eval python ../eval/run_eval.py --model gemini/gemini-3.5-flash-lite --split dev --rpm 15 --workers 3`; chỉ đọc cache: thêm `--offline`; thử vài câu: `--ids a,b` hoặc `--limit N`. Notebook: `uv run --group eval jupyter nbconvert --execute --to notebook --inplace ../eval/analysis.ipynb` (chạy từ thư mục eval/ nếu lỗi đường dẫn). Test: `uv run --group eval pytest ../eval/tests`.
- P7b: file `.env` của người dùng có `EXCEL2MD_MODEL=gemini/gemini-2.5-flash` (model này đã bị khóa) → luôn truyền `--model`. Key đặt sẵn trong core/.env, KHÔNG in ra.
- P7b ĐÃ XONG. Chạy lại toàn bộ chỉ từ cache: `uv run --group eval python ../eval/run_eval.py --model gemini/gemini-3.5-flash-lite --split all --offline`; sau khi sửa P2/P6 chạy bỏ `--offline` (chỉ các câu có ngữ cảnh ours đổi mới gọi model). Sửa code ở phân đoạn sau thì so lại trên DEV trước; test đã dùng để báo cáo, chạy lại test chỉ để đo lần cuối và ghi rõ là lượt đo thứ 2. Hạn mức free ~700 lượt/ngày/project. Kế hoạch "chờ P7b" của P5: merged_data ours 100% (test 5 câu), side_note 83,3% (6 câu) — không cần làm thêm; cột chữ trong bảng rút gọn: nay ít dùng vì ngữ cảnh gửi đủ dòng khi vừa ngân sách.
- Gợi ý phân đoạn sau (cần người dùng chọn thời điểm): (1) ~~sửa P2 cho noise~~ (xong ở P7c); (2) đo thêm model mạnh hơn (gemini-3.8-flash khi hết quá tải) — khác biệt cấu trúc có thể khác; (3) thêm 20–40 câu real (quan trọng nhất để kiểm chứng con số 100% của ours_tools).
- P7c: công cụ truy vấn dùng `from excel2md.ai import run_query, run_tool_loop, TOOL_SPEC, TOOLS_PROMPT`; `ask(doc, q, model, tools=True)` (không streaming) và CLI `excel2md ask <file> "<câu>" --tools`. P8/P11b nên bật công cụ mặc định cho chat (chính xác hơn hẳn), streaming chỉ ở lượt trả lời cuối. Nối mảnh bảng: hằng số đầu `detect/stitch.py`. Kết quả eval mới nhất: `eval/results/2026-12-04_*.csv`; notebook tự lấy file mới nhất (không tính file bắt đầu bằng `_`). Chạy eval tốn ~2 lượt gọi/câu cho ours_tools; hạn mức free ~500 lượt/ngày/project.
- P7d: kết quả mới nhất `eval/results/2026-12-07_*.csv` (6 chế độ). Chạy eval từ cache:
  `uv run --group eval python ../eval/run_eval.py --model gemini/gemini-3.5-flash-lite --split all --modes <...> --offline`.
  Hạn mức free tính theo PROJECT Google Cloud (key cùng project dùng chung hạn mức); key mới phải
  tạo "in new project". ~500 lượt/ngày/project. Đối chứng raw_csv_tools rất tốn token ở file large.
- P8/P11b: chat nên gọi `ask(doc, q, model, tools=True)` (ngữ cảnh gọn, Answer.tool_calls để hiển
  thị truy vấn đã chạy); streaming chỉ có ở chế độ không công cụ.

- P8/P9 (extension): đọc docs/RPC.md. Spawn `uv run excel2md serve` với `cwd` = `core/` (hoặc đường
  dẫn python của venv: `core/.venv/Scripts/python -m excel2md.cli serve`), dùng vscode-jsonrpc
  `StreamMessageReader/Writer`; truyền API key qua biến môi trường từ SecretStorage (không ghi
  file). Gửi `shutdown` + `exit` khi deactivate. Hủy bằng CancellationToken (vscode-jsonrpc tự gửi
  `$/cancelRequest`). Lắng nghe `ask/progress` để hiện truy vấn đang chạy.
- P8: thử máy chủ bằng tay `uv run python tests/manual_client.py [file] --model
  gemini/gemini-3.5-flash-lite` (`.env` của người dùng còn model cũ bị khóa → truyền `--model`
  hoặc sửa `.env`); `--no-ask` để không gọi model.
- P10 (theo dõi file): có thể dùng lại `DocumentCache` của máy chủ (đọc lại theo mtime); cập nhật
  từng sheet cần tách cache theo sheet.
- P9 (extension): lệnh trong extension/: `npm run build`, `npm test` (pretest tự build + tsc test),
  `npm run lint`, `npm run watch`. Nếu `node` không có trong PATH (terminal cũ): PowerShell
  `$env:Path = "C:\Program Files\nodejs;" + $env:Path`. F5: mở thư mục gốc repo, chọn "Chạy extension
  ExcelMind" (cửa sổ thử nghiệm mở `core/tests/fixtures`: VS Code không cho mở CÙNG một thư mục ở
  hai cửa sổ, mở thư mục gốc repo sẽ nhảy về cửa sổ chính; file .md sinh ra cạnh fixture, nhớ xóa
  hoặc đặt excelmind.outputDir ra ngoài repo).
- P10/P11: lấy API từ `activate()` hoặc dùng trực tiếp biến `server` trong extension.ts; gọi
  `server.request<T>("ask", {path, question, model, tools}, token)` — tự khởi động máy chủ, hủy bằng
  CancellationToken. Notification `ask/progress`/`ask/chunk`: cần thêm hàm đăng ký
  `onNotification` vào `PythonServer` và đăng ký lại sau mỗi lần khởi động lại (kết nối mới).
  `excelmind.useTools` đã có trong cài đặt, chưa dùng; `excelmind.model` trống thì không gửi `model`.
- P10: theo dõi file nên dùng `vscode.workspace.createFileSystemWatcher` ở extension rồi gọi
  `convert`; lỗi `ServerStartError` đã được thông báo, đừng hiện thêm.
- Test tích hợp mới: thêm vào `extension/src/test/*.test.ts` (mocha ui `tdd`: `suite`/`test`, timeout
  60 s), lấy API bằng `vscode.extensions.getExtension("excelmind.excelmind").activate()`; KHÔNG đổi
  cài đặt workspace trong test (sẽ ghi `.vscode/settings.json` của repo), dùng thư mục tạm.

- P10 (theo dõi file): `api.watch` (WatchManager) có `onDidSync` (mỗi lần đồng bộ, kèm ConvertResult)
  và `onDidChange`; webview xem trước (P11a) nên nghe `onDidSync` để tải lại. Chat (P11b) nghe
  notification `document/changed` {path, changes}: cần thêm `onNotification` vào `PythonServer` (đăng
  ký lại sau mỗi lần khởi động lại); `changes.summary` có sẵn câu tiếng Việt để báo trong chat.
  Dùng lõi: `from excel2md.incremental import diff_states, build_state, load_state`; cache:
  `state.cache.load(path, options)` trả `CacheResult` (có `rebuilt`). Test lõi: `tests/test_incremental.py`
  (chép fixture sang tmp_path, sửa bằng openpyxl, đẩy mtime bằng `os.utime`).
- P10: `fs.copyFile` trên Windows giữ mtime của file gốc — test dựa vào mtime phải `utimes` lại.

- P11a (webview): cài thư viện webview trong `extension/webview/` (`npm install` ở đó, hoặc
  `npm --prefix webview install`); build riêng `npm run build:webview`, watch `npm --prefix webview run watch`,
  test riêng `npm run test:webview`. Trang mới (chat P11b): thêm đầu vào vào `rolldownOptions.input` của
  `webview/vite.config.ts`, tạo `webview/src/chat/main.tsx` (đã có giữ chỗ), sinh HTML bằng
  `buildWebviewHtml(webview, webviewDistUri(extensionUri), "chat", tiêu đề)`; web component mới phải import
  `@vscode-elements/elements/dist/<tên>/index.js` và khai báo JSX ở `webview/src/shared/elements.d.ts`;
  sự kiện của web component nghe bằng `addEventListener` qua ref (vd. "change" của vscode-single-select).
- P11b (chat): dẫn nguồn "(Sheet X, dòng Y)" -> gọi `api.preview.reveal(file, sheet, row)` (mở panel nếu
  chưa mở, không mở Markdown). Nghe `document/changed` bằng `server.onNotification("document/changed", h)`
  (trả Disposable); so file bằng `fileKey()` của previewPanel.ts (đường dẫn máy chủ trả là realpath).
  Thêm kiểu message chat vào file riêng cạnh `src/preview/messages.ts` (chỉ kiểu + hằng, không import vscode).
- P11b (chat) ĐÃ XONG. Cho P12: (1) thử tay toàn bộ khung chat với model thật (F5, đặt key qua nút trong chat);
  (2) `.vscodeignore` chưa loại `media/` (cần giữ, là icon) — kiểm tra `vsce ls` có `media/excelmind.svg`,
  `webview/dist/chat.*`; (3) README extension nên có ảnh khung chat + giải thích liên kết nguồn; (4) cân nhắc
  lệnh "Hỏi về file này" ở menu chuột phải (gọi `api.chat.noteFile` + `workbench.view.extension.excelmind`).
  Mở khung chat bằng lệnh: `workbench.view.extension.excelmind`; test chờ `api.chat.onDidReady`. Thêm message chat:
  sửa `src/chat/messages.ts` (hai phía dùng chung), áp ở `webview/src/chat/chatModel.ts` (`applyMessage`).
  Kiểm tra key: `api.chat.checkApiKey()`.
- Test webview thật: chờ `api.preview.onDidRender`; Markdown Preview mở bất đồng bộ (lần đầu phải chờ
  extension markdown kích hoạt) nên test phải chờ tab xuất hiện.

- P12 (đóng gói) ĐÃ XONG. Tạo lại bản cài: `cd core; uv build` (wheel ở `core/dist/`), `cd extension;
  npm run package` (`excelmind-0.1.0.vsix`, tự build production), kiểm tra `npx vsce ls --no-dependencies`.
  Đổi phiên bản thì sửa CẢ `core/pyproject.toml`, `extension/package.json`, `EXPECTED_SERVER_VERSION`
  (`extension/src/python/protocol.ts`). Sau `npm run package`, `dist/extension.js` là bản minify: chạy
  `npm run build` lại trước khi debug F5. Thử cài sạch mà không đụng máy: đặt `UV_TOOL_DIR`,
  `UV_TOOL_BIN_DIR` sang thư mục tạm rồi `uv tool install <wheel>`; VS Code tạm bằng `--user-data-dir`
  + `--extensions-dir` (script mẫu đã dùng: @vscode/test-electron `runTests` với extension giả làm
  extensionDevelopmentPath và `--install-extension` qua CLI của bản VS Code trong `.vscode-test/`).
- Kết quả kiểm tra tay từ docs/MANUAL_TEST.md: ghi lỗi vào "Lỗi và hạn chế còn tồn" theo mã mục (A3, D5…).
  Demo: docs/DEMO.md (file 18_doanh_thu, 38_bang_luong; chép ra thư mục ngoài repo trước khi demo).

## Nhật ký (mới nhất ở trên)
- 2026-12-08 — Xong P12: extension tìm `excel2md serve` trên PATH (bản `uv tool install` wheel), model mặc định
  gemini-3.5-flash-lite, thông báo lỗi khởi động chỉ cách cài; an toàn dữ liệu: không ghi đè `.md` của người
  dùng, `.excel2md/.gitignore`, bỏ file theo dõi đã xóa; đóng gói `excelmind-0.1.0.vsix` (vsce, prepublish
  production, README, LICENSE MIT, repository) và wheel `excel2md-0.1.0`; thử cài sạch (ping 0.1.0 không cần
  core/); docs INSTALL, MANUAL_TEST, DEMO, README tiếng Việt; lint mở rộng sang webview/src. Lõi 409 qua, 1 skip
  (2 test mới); eval 37 qua; ruff (core + eval) sạch; extension 41 test qua (4 mới), webview 21 qua; lint, build sạch.
- 2026-12-08 — P11b bổ sung: hội thoại lưu bền qua `workspaceState` (persist/restore, ≤ 50 lượt, Xóa hội thoại xóa
  luôn); liên kết nguồn nhận thêm "Sheet X: dòng Y", tên sheet có ngoặc, nguồn trong ngoặc khác, in đậm/nghiêng
  (`prepareSourceMarkup`). Webview 21 test qua (3 mới); extension 37 qua (1 mới); lõi 407 qua, 1 skip; eval 37;
  ruff, build, lint sạch.
- 2026-12-08 — Xong P11b: khung chat WebviewView `excelmind.chat` trong Activity Bar "ExcelMind" (chọn file, các
  bước truy vấn theo ask/progress hoặc streaming ask/chunk, markdown-it tắt HTML, liên kết nguồn -> xem trước +
  reveal, "Cách tính", token/lượt truy vấn/thời gian, Dừng, Xóa hội thoại, ghi chú dữ liệu cập nhật, nút Đặt API
  key, getState/setState); lõi: `ask(history=)`, `AIError.kind`, `data.kind = "auth"`, method `ai_status`. Lõi 407
  qua, 1 skip (5 test mới); eval 37 qua; ruff sạch; extension 36 test qua (9 mới), webview 18 test qua (13 mới);
  build + lint sạch.
- 2026-12-08 — Xong P11a: `extension/webview/` (React + Vite + TS, một cấu hình hai đầu vào preview/chat), lệnh
  Xem trước (panel lưới ô gốc bên trái: colspan/rowspan, tô vùng bảng/mô tả, dropdown sheet, đoạn 500 dòng, báo
  cắt; Markdown Preview bên phải), CSP + nonce, `preview.reveal(file, sheet, row)`, tự làm mới theo
  `document/changed`; lõi: `get_sheet_grid start_row`; `PythonServer.onNotification`. Lõi 402 qua, 1 skip (1 test
  mới); eval 37 qua; ruff sạch; extension 25 test qua (5 mới), webview 5 test qua; build + lint sạch.
  Bổ sung cùng ngày: Xem trước file đang theo dõi đồng bộ qua `WatchManager.sync()` (không ghi đè mốc so sánh
  của P10); test reveal sang sheet khác (cả sheet ẩn, multi_sheet.xlsx) và test hồi quy theo dõi + xem trước
  (đã thử: fail với cách cũ). Extension 27 test qua; lõi 402 qua, 1 skip; eval 37; ruff, lint sạch.
- 2026-12-08 — Xong P10: gói `incremental/` (hash từng sheet, file trạng thái `.excel2md/<file>.cache.json`,
  tóm tắt thay đổi, nhật ký `<tên>.changelog.md`), `DocumentCache` chỉ xử lý lại sheet đổi (mọi method),
  `convert {incremental}` + notification `document/changed`, `build_document(reuse=)`; extension: lệnh
  Bật/tắt theo dõi (menu chuột phải), `WatchManager` (watcher theo thư mục, debounce 1,5 s, bỏ `~$*`, thử lại
  1/2/4 s, workspaceState), thanh trạng thái số file + giờ đồng bộ, thông báo thay đổi. Lõi 401 qua, 1 skip
  (19 test mới); eval 37 qua; ruff sạch; extension 20 test qua (10 mới), build + lint sạch.
- 2026-12-07 — Xong P9: khung extension TypeScript (esbuild, test-cli, F5), `PythonServer` (tìm lệnh
  chạy, ping + kiểm tra phiên bản, tự khởi động lại ≤3 lần, shutdown/exit/kill, stderr vào Output),
  lệnh Chuyển sang Markdown (tiến trình, preview bên cạnh, cảnh báo vào Output), Đặt API key
  (SecretStorage, bảng nhà cung cấp -> biến môi trường), thanh trạng thái, 7 cài đặt; thêm
  `excel2md/__main__.py`. Extension 10 test qua, lint sạch; lõi 382 qua, 1 skip; eval 37 qua; ruff sạch.
- 2026-12-07 — Xong P8: gói `server/` (JSON-RPC 2.0 qua stdio, khung Content-Length, luồng riêng cho
  mỗi request, $/cancelRequest, shutdown/exit, cache theo mtime; method ping, convert, ask
  (ask/progress, ask/chunk), get_sheet_grid, shutdown), lệnh `excel2md serve`, `on_tool_call` cho
  ask/run_tool_loop, docs/RPC.md, `tests/manual_client.py` (đã thử ask thật với gemini-3.5-flash-lite:
  đúng, 1 lần gọi công cụ). 20 test mới; lõi 382 qua, 1 skip; eval 37 qua; ruff sạch.
- 2026-12-07 — Xong P7d: phương pháp chính ExcelMind + truy vấn với ngữ cảnh gọn (`build_tool_context`), đối chứng CSV thô + truy vấn (`eval/naive_tools.py`), sửa P3 dòng nhóm -> cột "Nhóm", quy tắc cache rỗng sau hết lượt công cụ. Test 240 câu: chính 99,2% (token TB 5.879, large 5.237) so với CSV thô 88,8%, MarkItDown 89,6%, đối chứng 86,2% (McNemar p<0,001). Lõi 362 qua, 1 skip; eval 37 qua; ruff sạch.
- 2026-12-04 — Xong P7c: chạy nốt test lượt 2 (đổi key thêm 1 lần vì hạn mức ngày), gộp dev từ cache vào `results/2026-12-04_*.csv`, chạy notebook. Test 240 câu: raw_csv 88,8%, markitdown 89,6%, ours 89,2% (lượt 1: 84,2%; noise 70,6→94,1%), ours_tools 100% (McNemar p<0,001 so với cả hai baseline). Lõi 355 qua, 1 skip; eval 33 qua; ruff sạch.
- 2026-12-03 — P7c (chưa xong): `detect/stitch.py` (nối mảnh bảng), `is_group_total_row` (dòng "Cộng/Tổng <nhóm>"), `ai/query.py` + `ai/tools.py` (công cụ query_table, vòng lặp function calling), `ask(tools=True)`, CLI `--tools`, eval chế độ `ours_tools`; dev: 82,1 / 82,1 / 88,4 / 100%; phát hiện Gemini temperature 0 không tất định.
- 2026-12-02 — Xong P7b: chạy đủ dev + test (1.056 lượt, 0 lỗi; đổi key sau khi hết hạn mức ngày). Test 240 câu: raw_csv 88,8%, markitdown 89,6%, ours 84,2% (bỏ noise+large: 89,7/90,2/91,4%, không khác biệt có ý nghĩa; token ours ~1/2.6 toàn bộ, ~1/10 file lớn); thua rõ ở noise do lỗi tách vùng P2. Notebook thêm kiểm định McNemar. Lõi 326 qua, 1 skip; eval 30 qua; ruff sạch.
- 2026-12-02 — P7b (tiếp, chưa xong): sửa `ai/context.py` (gửi đủ dòng khi vừa ngân sách; dòng liên quan theo cột phân loại / tên / IDF), sửa `temperature` cho Gemini 3.x, model mẫu mới; dev ours 75,0% → 83,0% (baseline 82,1%), token ~1/4.5; test chạy 148/240 câu thì hết hạn mức ngày (chạy nốt sau khi reset); sửa lỗi ghi CSV khi dừng vì hạn mức. Lõi: 326 qua, 1 skip; eval: 30 qua; ruff sạch.
- 2026-12-02 — P7b (chưa xong, lượt 1): `eval/run_eval.py` (3 chế độ raw_csv/markitdown/ours, prompt chung, chấm luật + LLM, cache, giới hạn tốc độ + thử lại 429/503), `eval/analysis.ipynb`, 29 test eval (LLM giả); thêm markitdown[xlsx,xls], matplotlib, jupyter, ipykernel, pytest vào nhóm eval; chạy dev bằng gemini-3.5-flash-lite: raw 82,1%, markitdown 82,1%, ours 75,0% (bỏ large: 92,0/90,9/93,2%) — phát hiện lỗi file lớn (max_rows + ngân sách P5/P6). Lõi: 316 qua, 1 skip, ruff sạch.
- 2026-12-01 — P7a bổ sung: thêm 8 file (side_note, merged_data, xls, hidden_conflict; 60 file cũ không đổi), 3 câu cross_sheet/file multi_sheet (24 câu), câu "focus" vào cột %/ngày/tiền cho file vn_formats/csv; tổng 68 file, 352 câu (dev 22 file/112 câu, test 46/240); verify 132.202 ô, 0 file lệch, tái lập được (xls/xlsx so theo nội dung); validate/sample đọc được .xls. Lõi không đổi: 316 qua, 1 skip, ruff sạch.
- 2026-12-01 — Xong P7a: `eval/generator/` sinh 60 file (52 xlsx đã qua Excel tính lại công thức, 8 CSV UTF-8 BOM/cp1258), 306 câu hỏi 6 loại có đáp án tính bằng code, split theo file dev 18/test 42; `manifest.csv`, `truth/`; tự kiểm tra 130.480 ô khớp dữ liệu gốc (0 file lệch), tái lập được; `eval/tools/validate.py`, `sample_for_review.py`; thêm pywin32 (nhóm eval). Lõi không đổi: 316 qua, 1 skip, ruff sạch.
- 2026-12-01 — Xong P6: gói `ai/` (config + .env, ngữ cảnh theo ngân sách token với chọn bảng theo từ khóa và gửi dòng khớp, system prompt tiếng Việt, `ask` có/không streaming, lỗi LiteLLM tiếng Việt), lệnh `excel2md ask`, mở rộng `core/.env.example`, 24 test mới (LiteLLM giả); tổng 316 qua, 1 skip, ruff sạch.
- 2026-12-01 — P5 bổ sung: đánh dấu dòng tổng trong cột Dòng; `ColumnInfo.uncached` tách ô công thức thiếu cache khỏi ghi chú ô trống; cập nhật 4 golden (admin_form, totals, totals_options, large_table), 1 test mới; tổng 292 qua, 1 skip, ruff sạch. Ghi kế hoạch xử lý các hạn chế còn lại (P6, P7a, P7b).
- 2026-12-01 — Xong P5: `pipeline.py` (convert -> Document, gom cảnh báo), `export/markdown.py` (front matter, mô tả, Cấu trúc, dữ liệu có cột Dòng, rút gọn + thống kê, --include-formulas), `cli.py` (Typer, `excel2md convert`), entry point `excel2md.cli:run`, 15 file golden + cờ `--update-golden`, 45 test mới; tổng 291 qua, 1 skip, ruff sạch.
- 2026-12-01 — P4 bổ sung: ô lỗi Excel không làm hỏng kiểu cột (`ColumnInfo.errors`); dòng tổng theo công thức nhận thêm ô rời, `C:C`, tổng đầu bảng, bỏ qua sheet khác; 16 test mới; tổng 246 qua, 1 skip, ruff sạch. Các hạn chế khác chờ file thật (P7a).
- 2026-12-01 — Xong P4: `transform/clean.py` (làm sạch khoảng trắng/ô trống, số kiểu VN quyết định theo cả cột, %, tiền tệ, ngày ISO, suy kiểu cột, công thức mẫu, dòng tổng theo chữ và SUM/SUBTOTAL, thống kê), CleanTable/ColumnInfo, cờ `--clean` cho lệnh debug, 77 test mới; tổng 230 qua, 1 skip, ruff sạch.
- 2026-11-30 — Xong P3: module transform (tách tên bảng, đếm tầng tiêu đề, làm phẳng tiêu đề nhiều tầng, điền ô gộp dữ liệu, FlatTable, lệnh debug `python -m excel2md.transform`), file mẫu three_level_header.xlsx, 34 test mới; tổng 153 qua, 1 skip, ruff sạch.
- 2026-11-30 — Xong P2: module detect (ma trận numpy + ndimage.label 8 hướng, gộp bbox, heuristic TABLE/DESCRIPTION, lệnh debug `python -m excel2md.detect`), 40 test mới; tổng 119 qua, 1 skip, ruff sạch.
- 2026-11-29 — Xong P1: module reader (xlsx/xls/csv, ReaderError tiếng Việt, lệnh debug `python -m excel2md.reader`), 57 test mới (+1 skip); tổng 79 qua, 1 skip (chưa có .xls), ruff sạch.
- 2026-11-29 — Xong P0: cài môi trường, khởi tạo core/ (uv, excel2md), khung thư mục, 11 file mẫu và test (22 test qua, ruff sạch).
- 2026-11-29 — Tạo file tiến độ.
