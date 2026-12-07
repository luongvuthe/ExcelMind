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
6. Hỏi đáp AI bằng tiếng Việt, câu trả lời dẫn nguồn (Sheet X, dòng Y). AI gọi công cụ truy vấn
   có cấu trúc (query_table, JSON) chạy trên dữ liệu đã làm sạch để đếm/tổng/lọc/xếp hạng thay vì
   tự tính nhẩm (thêm sau đánh giá P7b, người dùng đồng ý mở rộng phạm vi).
7. Đánh giá thực nghiệm trên 30-50 file và 100+ câu hỏi có đáp án kiểm tra tay.

KHÔNG làm ở giai đoạn 1: sửa file Excel bằng AI, tự động phân tích, sinh/chạy code pandas/SQL
tùy ý (chỉ có truy vấn JSON giới hạn ở trên), tích hợp ứng dụng của nhóm khác, bản web.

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
  Sau ndimage.label + phân loại, detect/stitch.py nối mảnh của cùng một bảng: ngang qua 1 cột
  trống (cùng dòng bắt đầu, >=80% dòng dữ liệu chung, không mảnh nào có tên bảng 1 ô ở dòng đầu,
  không có vùng phía trên chỉ phủ một mảnh), dọc qua <=2 dòng trống (cùng cột, dòng đầu mảnh dưới
  khớp kiểu cột >=80% với các dòng dữ liệu cuối của mảnh trên; CSV nhận số/ngày theo hình dạng).
  (detect/models.py) kind là RegionKind (StrEnum); text chỉ có với DESCRIPTION (ô cùng dòng
  nối " | ", khác dòng xuống dòng); ref trả địa chỉ A1 ("C5:F10", một ô thì "A22").
- FlatTable(sheet_name, region, columns, rows, header_rows, source_rows, title, title_rows,
  data_merges, section_rows). (transform/models.py) columns là tên cột phẳng không trùng; rows
  là giá trị thô (None = ô trống/công thức thiếu cache); cột j ứng với cột Excel source_cols[j]
  (= region.min_col + j; khi có dòng nhóm thì cột 0 là cột "Nhóm" thêm vào, source_col 0);
  source_rows là số dòng Excel của từng dòng; title là tên bảng nằm sát trên bảng (đã tách khỏi
  tiêu đề cột); data_merges là ô gộp ngang trong phần dữ liệu; section_rows là các dòng nhóm
  ("I. Khối Đào tạo": một ô chữ gộp ngang >= 80% chiều rộng hoặc đánh số "I."/"A)", cần >= 2
  dòng như vậy) đã chuyển thành cột "Nhóm" điền xuống (P7d, headers.find_section_rows).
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
  Dòng tổng nhận theo: nhãn ("Tổng cộng", "Cộng:", "Total"...), công thức SUM/SUBTOTAL, hoặc
  dòng cộng nhóm "Cộng/Tổng <tên>" mà các ô còn lại chỉ là số (is_group_total_row; cần cho .xls
  và CSV vì không có công thức).
- Document(source, sheets, warnings, updated); SheetDoc(name, hidden, descriptions, tables,
  formulas). (export/models.py) descriptions là Region DESCRIPTION, tables là CleanTable;
  formulas là (dòng, cột) -> "=..." chỉ có khi include_formulas; warnings gom cảnh báo của
  reader và pipeline (sheet ẩn bị bỏ qua, sheet trống, sheet lỗi). ConvertOptions(max_rows=200,
  include_formulas, include_hidden, min_blank_rows) là tùy chọn của pipeline.convert().
- AIConfig(model, token_budget=30000) (ai/config.py), lỗi AIError tiếng Việt.
  Context(text, tokens, truncated, keywords, full_tables, partial_tables, omitted_tables)
  (ai/context.py) là Markdown gửi AI kèm danh sách bảng gửi đủ/một phần/không gửi dữ liệu.
  Answer(text, model, input_tokens, output_tokens, elapsed, context, tool_calls) (ai/qa.py);
  ask(..., tools=True, on_tool_call=f) gọi f({args, result}) sau mỗi lần chạy công cụ (P8);
  ask(..., stream=True) trả AnswerStream (lặp nhận từng đoạn chữ, xong thì có .answer);
  ask(..., tools=True) trả Answer (không streaming), tool_calls ghi {args, result} từng lần gọi.
  ToolRun(text, input_tokens, output_tokens, calls) (ai/tools.py) là kết quả vòng lặp công cụ.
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
- Ngữ cảnh: Markdown của render_markdown KHÔNG giới hạn số dòng; vừa ngân sách thì gửi hết.
  Vượt ngân sách thì giữ front matter, mô tả và phần Cấu trúc của mọi bảng, chỉ thêm dữ liệu
  cho bảng khớp từ khóa câu hỏi (bảng khớp tên cột được ưu tiên), mỗi bảng thử lần lượt:
  (1) đủ mọi dòng; (2) các dòng liên quan + dòng tổng + thống kê; (3) bản rút gọn max_rows
  (20 dòng đầu + 5 cuối + thống kê). Dòng liên quan (P7b): lọc theo cột phân loại nếu câu
  hỏi nêu giá trị (`filter_rows`, khác cột AND, cùng cột OR); không có thì dòng nêu đích
  danh một ô hiếm (`exact_cell_rows`, tên người/mã) rồi dòng có điểm IDF ≥ 50% điểm cao nhất
  (`row_scores`, bỏ từ khóa khớp tên cột, khớp trong từng ô); quá nhiều thì lấy số dòng điểm
  cao nhất còn vừa (tìm nhị phân). Mọi phần bị lược đều có ghi chú trong ngữ cảnh.
- Dòng lệnh: excel2md ask <file> "<câu hỏi>" [--model] [--no-stream] [--max-rows] [--tools];
  câu trả lời ra stdout, số token, thời gian, số lần gọi công cụ ra stderr.
- Công cụ truy vấn (ai/query.py, ai/tools.py): `query_table` nhận JSON {sheet, table (số "## Bảng
  n"), filters [{column, op: = != > >= < <= contains in, value}], group_by, aggregate {op: count
  sum mean min max median, column}, sort {column|"value", desc}, limit, columns}; chạy trên
  CleanTable (bỏ dòng tổng; so chữ không phân biệt hoa thường/dấu; số nhận cả "1.500.000"; cột
  phần trăm nhận đơn vị %), trả JSON kèm "Dòng"/source_rows để dẫn nguồn; lỗi truy vấn trả
  {"error"} kèm danh sách cột để AI sửa. Phản hồi rỗng được thử lại 1 lần kèm lời nhắc. Vòng lặp tối đa MAX_TOOL_ROUNDS=5 lượt, lượt cuối
  tool_choice="none". KHÔNG chạy code tùy ý.
- Ngữ cảnh khi có công cụ (`ask(tools=True)`, P7d): `build_tool_context` — front matter, mô tả,
  Cấu trúc mọi bảng, TOOL_SAMPLE_ROWS=5 dòng mẫu + dòng nêu đích danh trong câu hỏi + dòng tổng,
  và giá trị các cột phân loại (cột chữ ≤ 50 giá trị, có lặp); bảng ≤ 10 dòng gửi đủ. Không cần
  ngân sách token: kích thước gần như không phụ thuộc số dòng; mọi dữ liệu khác đọc qua
  query_table. `run_tool_loop` nhận thêm `tool_spec`/`execute` (bộ đánh giá dùng cho đối chứng).
- **"ExcelMind + truy vấn" (tools=True) là phương pháp chính để đánh giá dự án (quyết định
  2026-12-07)**; chế độ không công cụ là thí nghiệm bóc tách. CLI vẫn mặc định `--no-tools`
  (giữ hành vi/test cũ, có streaming); chat của extension (P8/P11b) nên bật công cụ.
- litellm chỉ được import khi gọi model/đếm token (import mất ~10 giây); máy chủ JSON-RPC nạp sẵn
  ở luồng nền khi khởi động.
- Gọi model: temperature 0 kèm `allowed_openai_params=["temperature"]` (LiteLLM chặn tham số
  này với Gemini 3.x). Model mẫu: gemini/gemini-3.5-flash-lite (gemini-2.5-flash không còn mở
  cho key mới).

## Máy chủ JSON-RPC (server/, P8)
- `excel2md serve [--no-preload]`: JSON-RPC 2.0 qua stdio, khung Content-Length như LSP. Đặc tả
  method/notification/mã lỗi ở docs/RPC.md (extension đọc file đó).
- Method: ping, convert, ask (mặc định tools=true; notification ask/progress, ask/chunk nếu
  tools=false), get_sheet_grid (lưới ô gốc + ô gộp + vùng P2 cho webview), shutdown; notification
  client gửi: $/cancelRequest, exit.
- Mỗi request một luồng daemon; stdout ghi qua khóa; fd 1 chuyển sang stderr khi khởi động
  (stdout chỉ còn tin nhắn). Cache Workbook/Document theo (đường dẫn, mtime, kích thước).
  Hủy: trả lỗi -32800 ngay, luồng dừng ở điểm kiểm tra (callback `on_tool_call` của
  `ask`/`run_tool_loop`, mỗi đoạn stream), kết quả muộn bị bỏ.
- Server chỉ gọi pipeline/export/ai; không dùng `cli.run()`.
- Chạy bằng `excel2md serve` hoặc `python -m excel2md serve` (`excel2md/__main__.py`, thêm ở P9).

## VS Code Extension (extension/, P9)
- id `excelmind.excelmind`, engines.vscode `^1.105.0` (khớp @types/vscode `~1.105.0`), kích hoạt
  `onStartupFinished` (thanh trạng thái hiện ngay; máy chủ chỉ khởi động khi cần lần đầu).
- Đóng gói bằng esbuild: `src/extension.ts` -> `dist/extension.js` (CJS, `vscode` external). Test
  biên dịch riêng bằng tsc (`tsconfig.test.json`) ra `out/`, chạy bằng @vscode/test-cli
  (`.vscode-test.mjs`: tải VS Code stable vào `.vscode-test/`, mở thư mục gốc repo làm workspace).
- Máy chủ (`src/python/pythonServer.ts`): thử lần lượt `excelmind.pythonPath` (có thì CHỈ dùng nó)
  -> `<root>/core/.venv/Scripts/python.exe` (Linux/macOS `bin/python`) -> `uv run --project <root>/core
  python -m excel2md serve` -> `py`, `python`, `python3` trên PATH; `<root>` là các thư mục workspace
  rồi thư mục cha của extension (chạy từ mã nguồn). cwd = `core/` nếu có (để tìm `core/.env`). Mỗi
  cách: spawn + vscode-jsonrpc + `ping` (30 s, uv 180 s); lỗi thì thử cách sau. Chết bất ngờ: tự
  khởi động lại tối đa `MAX_RESTARTS=3` lần liên tiếp (đếm lại sau 60 s chạy ổn). Tắt: `shutdown`
  (2 s) -> `exit` -> chờ 2 s -> kill. stderr ghi vào Output Channel "ExcelMind" với tiền tố `[python]`.
- API key: SecretStorage, khóa `excelmind.apiKey.<nhà cung cấp>`. Bảng nhà cung cấp -> biến môi trường
  duy nhất ở `src/python/apiKeys.ts` (`PROVIDER_KEY_ENV`; model trống = gemini). Khi spawn chỉ truyền
  key của nhà cung cấp ứng với cài đặt `excelmind.model` (và `EXCEL2MD_MODEL` nếu model không trống);
  không có key đã lưu thì không đặt biến (máy chủ đọc `.env`). Đặt key, đổi `pythonPath`/`model` thì
  khởi động lại máy chủ (nếu đang chạy).
- Lệnh: `excelmind.convertToMarkdown` (Command Palette, chuột phải Explorer/tab với .xlsx/.xls/.csv,
  chọn nhiều file được; trả về `ConvertOutcome[]`), `excelmind.setApiKey`, `excelmind.showOutput`,
  `excelmind.restartServer`. Cài đặt: pythonPath, outputDir, maxRows, includeFormulas, includeHidden,
  model, useTools.
- `activate()` trả `ExcelMindApi {server, output, statusBar}`; phân đoạn sau gọi
  `server.request<T>(method, params, token)` (tự khởi động máy chủ, hủy qua CancellationToken).

## Bộ dữ liệu đánh giá (eval/, P7a)
- Sinh lại: (trong core/) `uv run --group eval python ../eval/generator/build.py`
  [--no-excel] [--skip-verify]; tự chạy verify.py ở cuối. Seed cố định (BASE_SEED=20261201).
- questions.yaml: danh sách mục {id, file, sheet, question, answer, answer_type, tolerance,
  category, layout, split, source, verified}. answer_type: number | percent (đơn vị %, ví dụ
  85.3) | text | list (không xét thứ tự, tối đa 5 mục) | date (yyyy-mm-dd). tolerance là sai
  số tuyệt đối cho number/percent, null cho loại khác. sheet: tên sheet; danh sách 2 sheet với
  cross_sheet; null với CSV. category: lookup | aggregate | count | compare | filter |
  cross_sheet. Đáp án KHÔNG tính dòng cộng/tổng.
- Đặc điểm bố cục (layout): simple, offset, merged_rows, multi_header, multi_table, form,
  totals, vn_formats, multi_sheet, noise, large, csv, side_note (ghi chú bên phải bảng, cùng
  dòng), merged_data (dòng nhóm "I. …" gộp ngang thay cho cột nhóm), xls (lưu .xls bằng
  Excel), hidden_conflict (sheet ẩn "<tên> (bản cũ)" có số liệu khác; đáp án theo sheet hiện);
  thêm formula_no_cache nếu file còn công thức chưa có giá trị cache (chỉ khi sinh không có Excel).
- File mới luôn THÊM VÀO CUỐI `PLAN` (build.py) và thêm một đợt vào `SPLIT_BATCHES`, để file cũ
  giữ nguyên seed, tên, nội dung và split.
- Câu hỏi file thật: chép file vào eval/dataset/files/real/, thêm mục `file: real/<tên>`,
  `source: real` vào questions.yaml (build.py giữ nguyên các mục này khi chạy lại).

## Chạy đánh giá (eval/run_eval.py, P7b)
- Lệnh (trong core/): `uv run --group eval python ../eval/run_eval.py --model <model> --split
  dev|test|all [--modes raw_csv,markitdown,ours,ours_tools,ours_tools_lite,raw_csv_tools] [--limit N]
  [--ids a,b] [--rpm 15] [--workers 3] [--offline] [--judge-model M]`. Model mặc định:
  EXCEL2MD_MODEL hoặc gemini/gemini-3.8-flash. Không có `--modes` thì chạy cả 6 chế độ.
- 6 chế độ: raw_csv (pandas `header=None` -> `to_csv` từng sheet, CSV gốc gửi nguyên văn bản),
  markitdown (MarkItDown), ours (`pipeline.convert` + `ai.build_context`, ngân sách 30000),
  ours_tools (ngữ cảnh giống ours + công cụ query_table qua `ai.run_tool_loop`; prompt thêm
  `ai.TOOLS_PROMPT`), **ours_tools_lite** (phương pháp chính, P7d: `ai.build_tool_context` +
  query_table, đúng như `ask(tools=True)`), **raw_csv_tools** (đối chứng, P7d: ngữ cảnh như raw_csv
  + cùng vòng lặp và cùng bộ chạy truy vấn nhưng trên bảng pandas đọc thô — `eval/naive_tools.py`:
  mỗi sheet một bảng, tên cột từ dòng `header_row` do AI chọn, kiểu theo dtype, KHÔNG tách
  bảng/làm phẳng tiêu đề/làm sạch số/đánh dấu dòng tổng; prompt `RAW_TOOLS_PROMPT`). Chế độ có
  công cụ cache thêm TOOLS_VERSION; mỗi lượt gọi trong vòng lặp đi qua `Client.call_raw` có giới
  hạn tốc độ/thử lại. Cùng system prompt TRUNG LẬP (không phải prompt P6) và temperature 0; dòng
  cuối câu trả lời là `ĐÁP ÁN: <giá trị>`.
- Chấm: number/percent theo tolerance (số kiểu VN/Anh; số mơ hồ "1.500" thử cả 2 cách hiểu;
  percent nhận cả 0.853); date so ISO; text/list chuẩn hóa (bỏ dấu, chữ thường) rồi so khớp, không
  khớp thì LLM chấm (JSON correct + reason). "KHÔNG ĐỦ DỮ LIỆU" = sai.
- Cache: `eval/cache/<2 ký tự>/<sha256>.json` (không commit; phản hồi rỗng trong cache bị bỏ qua và gọi lại, trừ khi rỗng sau khi đã
  dùng hết MAX_TOOL_ROUNDS lượt công cụ — thất bại thật, giữ làm kết quả cuối), khóa = PROMPT_VERSION + model + chế
  độ + file + câu hỏi + hash dữ liệu gửi đi (bỏ dòng `updated:`). Lượt chấm cache riêng
  (JUDGE_VERSION). Sửa prompt/cách chấm thì tăng hằng số phiên bản.
- Giới hạn tốc độ `--rpm` (dùng chung mọi luồng); lỗi 429/503/timeout thử lại tối đa 8 lần
  (theo retryDelay của API hoặc 5 s nhân đôi, tối đa 120 s); hết hạn mức theo ngày thì dừng,
  ghi phần đã có, mã thoát 2.
- Kết quả: `eval/results/<ngày>_<model>.csv` (gộp theo id + mode, dòng lỗi không ghi đè dòng đã
  chấm). Cột: id, mode, split, correct, tokens_in, tokens_out, latency, rồi file, source,
  category, layout, answer_type, gold, extracted, method (rule|llm|none), judge_reason,
  truncated, context_chars, tool_calls, error, response. `correct` trống = lỗi gọi model, không tính tỉ lệ.
- Phân tích: `eval/analysis.ipynb` (chạy lại: `uv run --group eval jupyter nbconvert --execute
  --to notebook --inplace ../eval/analysis.ipynb`); biểu đồ lưu `results/chart_*.png`.
- Test: `uv run --group eval pytest ../eval/tests` (LLM giả, không gọi mạng).

## Công nghệ
- Python 3.12, quản lý bằng uv. openpyxl, xlrd, pandas, numpy, scipy (ndimage.label để
  phát hiện vùng bảng), charset-normalizer, python-dateutil, PyYAML, Typer, LiteLLM,
  python-dotenv. Dev: pytest, ruff. Nhóm eval: pywin32 (P7a: mở file bằng Microsoft Excel
  qua COM để tính lại công thức và lưu giá trị cache); P7b: markitdown[xlsx,xls] (baseline
  so sánh; thêm extra xls vì bộ dữ liệu có file .xls), matplotlib (biểu đồ), jupyter +
  ipykernel (notebook phân tích), pytest (chạy test eval/tests bằng `--group eval`).
- TypeScript, Node.js LTS, VS Code Extension API, vscode-jsonrpc, esbuild, @vscode/test-cli.
  Webview: React + Vite, @vscode-elements/elements, markdown-it. Đóng gói: @vscode/vsce.
- Extension (P9, cài bằng npm trong extension/): vscode-jsonrpc 10 (khung Content-Length giống
  máy chủ P8, hủy bằng CancellationToken). Dev: typescript 6, esbuild 0.28 (đóng gói 1 file),
  @types/vscode ~1.105.0 (khớp engines.vscode), @types/node, @vscode/test-cli + @vscode/test-electron
  + mocha + @types/mocha (test trong VS Code thật), eslint + typescript-eslint (`npm run lint`).
- AI: LiteLLM (Gemini khi phát triển, tùy chọn Ollama).
- Máy chủ JSON-RPC (P8) chỉ dùng thư viện chuẩn (json, threading), không thêm thư viện.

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
                   gộp bbox), classify.py (heuristic TABLE/DESCRIPTION), stitch.py (nối mảnh
                   bảng bị cột/dòng trống cắt rời), __main__.py (lệnh debug)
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
                   sách token; build_tool_context: ngữ cảnh gọn khi có công cụ), prompts.py (system prompt tiếng Việt), qa.py (ask, Answer,
                   AnswerStream, đổi lỗi LiteLLM sang AIError), query.py (query_table: truy vấn
                   JSON trên CleanTable, TOOL_SPEC), tools.py (vòng lặp function calling)
      server/      __init__.py (serve, Server), app.py (vòng đọc stdin, Server: điều phối
                   request/notification, luồng, hủy, shutdown/exit), protocol.py (khung
                   Content-Length, MessageWriter có khóa, mã lỗi, RpcError), methods.py (các
                   method, RequestContext, ServerState), cache.py (DocumentCache theo mtime),
                   grid.py (lưới ô gốc, chữ hiển thị kiểu VN)
      pipeline.py  convert(path, options) -> Document; build_document(workbook, options)
      cli.py       Typer: excel2md convert, ask, serve; entry point excel2md.cli:run
    tests/         test_*.py, conftest.py (cờ --update-golden), manual_client.py (thử máy chủ
                   JSON-RPC bằng tay, ask gọi model thật), fixtures/ (file mẫu,
                   fixtures/real/ file thật), golden/ (file .md kỳ vọng của test_export.py)
  eval/            generator/ và tools/ KHÔNG import code từ core/src (bộ dữ liệu độc lập với hệ
                   thống được đánh giá); chỉ run_eval.py và naive_tools.py import excel2md
    generator/     build.py (kế hoạch ~60 file, seed, chia split, ghi kết quả), domains.py
                   (6 lĩnh vực -> dữ liệu gốc), layouts.py (trình bày xlsx/csv theo đặc điểm bố
                   cục), questions.py (câu hỏi + đáp án tính bằng code), excel_recalc.py (pywin32),
                   verify.py (đọc lại file so với dữ liệu gốc), common.py, schema.py (hằng số chung)
    tools/         validate.py (kiểm tra questions.yaml), sample_for_review.py (in câu hỏi kèm ô)
    dataset/       files/ (file sinh ra; files/real/ file thật do người dùng thêm),
                   questions.yaml, manifest.csv, truth/ (đáp án gốc + vị trí ô từng file, CHỈ
                   dùng để chấm/kiểm tra, không đưa cho hệ thống)
    run_eval.py    chạy đánh giá 6 chế độ, chấm điểm, cache, ghi kết quả (P7b–P7d)
    naive_tools.py công cụ truy vấn đối chứng trên bảng pandas đọc thô (chế độ raw_csv_tools, P7d)
    analysis.ipynb bảng/biểu đồ tỉ lệ đúng, token, phân tích lỗi, kiểm định McNemar (P7b–P7d)
    tests/         test_run_eval.py (bộ chấm, cache, thử lại; LLM giả)
    cache/         phản hồi model đã cache (trong .gitignore)
    results/       <ngày>_<model>.csv, chart_*.png (commit để báo cáo)
  .vscode/         launch.json + tasks.json: F5 từ thư mục gốc repo chạy extension, cửa sổ thử
                   nghiệm mở core/tests/fixtures (P9)
  extension/       package.json, tsconfig.json (+ tsconfig.test.json), esbuild.js, eslint.config.mjs,
                   .vscode-test.mjs, .vscode/ (F5 khi mở riêng extension/), dist/ (build, không commit)
    src/           extension.ts (activate/deactivate, đăng ký lệnh), statusBar.ts
      python/      pythonServer.ts (tiến trình + kết nối JSON-RPC), serverCommand.ts (tìm lệnh chạy),
                   apiKeys.ts (nhà cung cấp -> biến API key), protocol.ts (kiểu RPC, phiên bản cần)
      commands/    convert.ts (Chuyển sang Markdown), apiKey.ts (Đặt API key, biến môi trường spawn)
      test/        unit.test.ts (thuần), extension.test.ts (máy chủ thật, không gọi AI)
    webview/       (P11a/P11b)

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
