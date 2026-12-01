# ExcelMind — Trợ lý AI cho Excel

## Mục tiêu
Giúp người dùng làm việc với Excel nhanh hơn nhờ AI, không cần biết công thức hay lệnh.
- Giai đoạn 1 (môn Dự án khoa học, ĐANG LÀM): AI đọc hiểu chính xác file Excel.
  Excel -> tiền xử lý thông minh -> Markdown kèm schema -> hỏi đáp AI, dạng VS Code Extension.
- Giai đoạn 2 (khóa luận, CHƯA LÀM): ra lệnh cho AI sửa Excel, tự động phân tích,
  xử lý file lớn bằng truy vấn, tích hợp vào ứng dụng quản lý file (VS Code extension)
  của nhóm khác, chạy cả desktop và web (code-server).

## Đóng góp chính (điểm khác biệt)
Các tool chuyển Excel sang Markdown có sẵn (ví dụ MarkItDown) chuyển máy móc nên vỡ cấu
trúc với ô gộp, tiêu đề nhiều tầng, nhiều bảng trong một sheet, biểu mẫu hành chính.
ExcelMind tiền xử lý để AI hiểu đúng cấu trúc, và CHỨNG MINH BẰNG SỐ LIỆU: so tỉ lệ AI
trả lời đúng khi dùng CSV thô, MarkItDown và ExcelMind trên cùng bộ câu hỏi.
Ngoài ra: xử lý cục bộ, hỗ trợ mô hình chạy trên máy (Ollama), theo dõi file liên tục,
mã nguồn mở, hướng tới người dùng Việt Nam.

## Chức năng giai đoạn 1
1. Đọc file: .xlsx, .xls, .csv; mọi sheet; giá trị, công thức, định dạng số, ô gộp.
2. Tiền xử lý: phát hiện vùng bảng và vùng mô tả; xử lý ô gộp; làm phẳng tiêu đề
   nhiều tầng; chuẩn hóa số/ngày kiểu Việt Nam; suy ra kiểu cột; đánh dấu dòng tổng.
3. Xuất Markdown kèm schema, tối ưu cho AI.
4. Theo dõi file: lưu Excel thì tự cập nhật, chỉ xử lý lại sheet thay đổi, có nhật ký.
5. VS Code Extension: lệnh, menu chuột phải, cài đặt, xem trước song song, khung chat.
6. Hỏi đáp AI bằng tiếng Việt, câu trả lời dẫn nguồn (Sheet X, dòng Y).
7. Đánh giá thực nghiệm trên 30-50 file và 100+ câu hỏi có đáp án kiểm tra tay.

KHÔNG làm ở giai đoạn 1: sửa file Excel bằng AI, tự động phân tích, truy vấn pandas/SQL
cho file lớn, tích hợp ứng dụng của nhóm khác, bản web.

## Kiến trúc
VS Code Extension (TypeScript, extension/) <-> JSON-RPC 2.0 qua stdio <-> lõi Python (core/).
Luồng xử lý trong lõi:
reader -> detect -> transform (headers, merges, clean) -> export (markdown) -> ai (hỏi đáp)
Mỗi bước là một gói con, nhận đầu ra của bước trước, test được độc lập.
pipeline.py nối các bước; cli.py và server/ chỉ gọi pipeline, không chứa logic xử lý.

## Mô hình dữ liệu chính
- Workbook(path, sheets, warnings); Sheet(name, hidden, n_rows, n_cols, cells, merged_ranges);
  Cell(row, col, value, formula, number_format, data_type, value_missing).
  (reader/models.py) cells là dict (dòng, cột) -> Cell, chỉ chứa ô có dữ liệu thật;
  n_rows/n_cols là dòng/cột cuối có dữ liệu; merged_ranges là (min_row, min_col, max_row, max_col);
  data_type thuộc string | number | bool | date | error | unknown (unknown = thiếu giá trị cache).
  Lỗi đọc file: ReaderError, thông báo tiếng Việt.
- Region(kind: TABLE | DESCRIPTION, sheet_name, min_row, min_col, max_row, max_col, text).
  (detect/models.py) kind là RegionKind (StrEnum); text chỉ có với DESCRIPTION (ô cùng dòng
  nối " | ", khác dòng xuống dòng); ref trả địa chỉ A1 ("C5:F10", một ô thì "A22").
- FlatTable(sheet_name, region, columns, rows, header_rows, source_rows, title, title_rows,
  data_merges). (transform/models.py) columns là tên cột phẳng không trùng; rows là giá trị
  thô (None = ô trống/công thức thiếu cache); cột j ứng với cột Excel region.min_col + j
  (source_cols); source_rows là số dòng Excel của từng dòng; title là tên bảng nằm sát trên
  bảng (đã tách khỏi tiêu đề cột); data_merges là ô gộp ngang trong phần dữ liệu.
- CleanTable(flat, columns, rows, source_rows, total_indices). (transform/models.py)
  rows là giá trị đã chuẩn hóa: số int/float (phần trăm đã chia 100), ngày là chuỗi ISO
  "yyyy-mm-dd", bool, chữ đã cắt khoảng trắng, None = trống; dòng/cột trống đã bị bỏ.
  columns là ColumnInfo(name, kind, source_col, currency, number_format, formula, empty, errors,
  stats); errors là số ô lỗi Excel ("#DIV/0!"…, giữ nguyên chuỗi trong rows);
  kind là ColumnKind (integer | number | percent | currency | date | text | boolean | mixed);
  formula là công thức mẫu dạng "=C{r}+D{r}" nếu cột tính toán; uncached là số ô công thức
  thiếu cache (đã tính trong empty); stats là
  ColumnStats(count, missing, min, max, mean, sum) cho cột số, không tính dòng tổng.
  total_indices là chỉ số dòng tổng trong rows (total_source_rows cho số dòng Excel).
- Document(source, sheets, warnings, updated); SheetDoc(name, hidden, descriptions, tables,
  formulas). (export/models.py) descriptions là Region DESCRIPTION, tables là CleanTable;
  formulas là (dòng, cột) -> "=..." chỉ có khi include_formulas; warnings gom cảnh báo của
  reader và pipeline (sheet ẩn bị bỏ qua, sheet trống, sheet lỗi). ConvertOptions(max_rows=200,
  include_formulas, include_hidden, min_blank_rows) là tùy chọn của pipeline.convert().
- AIConfig(model, token_budget=30000) (ai/config.py), lỗi AIError tiếng Việt.
  Context(text, tokens, truncated, keywords, full_tables, partial_tables, omitted_tables)
  (ai/context.py) là Markdown gửi AI kèm danh sách bảng gửi đủ/một phần/không gửi dữ liệu.
  Answer(text, model, input_tokens, output_tokens, elapsed, context) (ai/qa.py);
  ask(..., stream=True) trả AnswerStream (lặp nhận từng đoạn chữ, xong thì có .answer).
Chỉ số dòng/cột bắt đầu từ 1 giống Excel. Luôn giữ số dòng Excel gốc để dẫn nguồn.

## Định dạng Markdown đầu ra
- Front matter YAML: source, updated, sheets, warnings.
- Mỗi sheet: tiêu đề "# Sheet: <tên>"; vùng mô tả thành dòng "> Thông tin mô tả: ...".
- Mỗi bảng: "## Bảng <n> (vùng A5:F42)", bảng "Cấu trúc" (Cột | Kiểu | Ghi chú), dòng
  "Dữ liệu: (N dòng, dòng X là dòng tổng)", rồi bảng dữ liệu có cột đầu "Dòng".
- Bảng vượt max_rows (mặc định 200): cấu trúc + 20 dòng đầu + 5 dòng cuối (và mọi dòng
  tổng) + bảng thống kê cột số, ghi rõ đã rút gọn; chỗ bị lược là một dòng "…".
- Chi tiết: tên bảng (nếu có) ghi sau số bảng "## Bảng 1: <tên> (vùng A1:K10)"; mô tả và bảng
  xếp theo vị trí trên sheet; giá trị in dạng máy đọc (không phân cách hàng nghìn, thập phân
  ".", phần trăm "12.5%", ngày ISO, TRUE/FALSE, ô lỗi giữ nguyên); "|" -> "\|", xuống dòng
  -> "<br>"; --include-formulas in "giá trị (=công thức)" hoặc chỉ công thức nếu thiếu cache.
- Cột "Dòng" của dòng tổng ghi "6 (tổng)"; Ghi chú tách "k ô trống" và "k ô công thức chưa có
  kết quả tính sẵn".
- Dòng lệnh: excel2md convert <file|thư mục> [--out] [--max-rows] [--include-formulas]
  [--include-hidden]; mặc định ghi <tên>.md cạnh file gốc.

## Hỏi đáp AI (ai/)
- Cấu hình: biến môi trường hoặc file .env (tìm từ thư mục hiện tại đi lên, không ghi đè
  biến đã có): EXCEL2MD_MODEL (cú pháp LiteLLM: gemini/<model>, ollama/<model>),
  EXCEL2MD_TOKEN_BUDGET (mặc định 30000), API key theo tên biến của LiteLLM (GEMINI_API_KEY…).
  Mẫu ở core/.env.example (chép thành core/.env).
- Ngữ cảnh: Markdown của render_markdown; vượt ngân sách thì giữ front matter, mô tả và
  phần Cấu trúc của mọi bảng, chỉ thêm dữ liệu cho bảng khớp từ khóa câu hỏi (bảng khớp tên
  cột được ưu tiên); bảng khớp mà quá lớn thì chỉ gửi dòng khớp + dòng tổng; mọi phần bị
  lược đều có ghi chú trong ngữ cảnh.
- Dòng lệnh: excel2md ask <file> "<câu hỏi>" [--model] [--no-stream] [--max-rows]; câu trả
  lời ra stdout, số token và thời gian ra stderr.
- litellm chỉ được import khi gọi model/đếm token (import mất ~10 giây).

## Công nghệ
- Python 3.12, quản lý bằng uv. openpyxl, xlrd, pandas, numpy, scipy (ndimage.label để
  phát hiện vùng bảng), charset-normalizer, python-dateutil, PyYAML, Typer, LiteLLM,
  python-dotenv. Dev: pytest, ruff. Nhóm eval: markitdown[xlsx], matplotlib, jupyter.
- TypeScript, Node.js LTS, VS Code Extension API, vscode-jsonrpc, esbuild, @vscode/test-cli.
  Webview: React + Vite, @vscode-elements/elements, markdown-it. Đóng gói: @vscode/vsce.
- AI: LiteLLM (Gemini khi phát triển, tùy chọn Ollama).

## Cấu trúc thư mục
ExcelMind/
  CLAUDE.md, README.md
  docs/            PROJECT.md, PROGRESS.md, RPC.md (từ P8), DEMO.md (P12)
  core/            pyproject.toml, .env.example (mẫu cấu hình AI; .env thật không commit)
    src/excel2md/  reader/ detect/ transform/ export/ ai/ server/ pipeline.py cli.py
      reader/      __init__.py (read_workbook), models.py, errors.py, xlsx_reader.py,
                   xls_reader.py, csv_reader.py, __main__.py (lệnh debug)
      detect/      __init__.py (detect_regions, detect_workbook), models.py (Region,
                   RegionKind), grid.py (ma trận ô có dữ liệu), regions.py (ndimage.label,
                   gộp bbox), classify.py (heuristic TABLE/DESCRIPTION), __main__.py (lệnh debug)
      transform/   __init__.py (flatten_region, flatten_sheet, clean_table, clean_tables),
                   models.py (FlatTable, CleanTable, ColumnInfo, ColumnKind, ColumnStats),
                   merges.py (MergeMap, điền dữ liệu ô gộp), headers.py (tên bảng, số tầng
                   và làm phẳng tiêu đề), flatten.py (nối các bước P3), clean.py (làm sạch,
                   chuẩn hóa số/ngày, suy kiểu cột, dòng tổng, thống kê),
                   __main__.py (lệnh debug, --clean in bảng đã làm sạch)
      export/      __init__.py (render_markdown, ConvertOptions, Document), models.py
                   (ConvertOptions, Document, SheetDoc), markdown.py (xuất Markdown)
      ai/          __init__.py (ask, build_context, load_config...), config.py (model, ngân
                   sách, .env, import_litellm), context.py (từ khóa, chọn bảng theo ngân
                   sách token), prompts.py (system prompt tiếng Việt), qa.py (ask, Answer,
                   AnswerStream, đổi lỗi LiteLLM sang AIError)
      pipeline.py  convert(path, options) -> Document; build_document(workbook, options)
      cli.py       Typer: excel2md convert, excel2md ask; entry point excel2md.cli:run
    tests/         test_*.py, conftest.py (cờ --update-golden), fixtures/ (file mẫu,
                   fixtures/real/ file thật), golden/ (file .md kỳ vọng của test_export.py)
  eval/            dataset/ (files/, questions.yaml), tools/, cache/, results/, analysis.ipynb
  extension/       src/, webview/, package.json

## Quy ước code
- Tên biến, hàm, file bằng tiếng Anh; docstring và comment tiếng Việt ngắn gọn.
- Thông báo lỗi cho người dùng bằng tiếng Việt, không để lộ traceback.
- Type hint đầy đủ, dùng dataclass cho mô hình dữ liệu.
- Lõi xử lý không print ra stdout (stdout dành cho JSON-RPC); dùng logging ra stderr.
- Mỗi module có test pytest; file Excel mẫu sinh bằng tests/fixtures/generate_fixtures.py.
- Heuristic (ngưỡng, từ khóa) gom thành hằng số hoặc tham số ở đầu module để dễ chỉnh.
- API key chỉ ở .env (Python) hoặc SecretStorage (extension), không bao giờ commit.

## Môi trường
Windows + PowerShell. Đường dẫn repo có dấu cách, luôn đặt trong ngoặc kép.
Lệnh Python chạy bằng uv run trong core/.
