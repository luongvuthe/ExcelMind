# Giao thức JSON-RPC giữa extension và lõi Python (P8)

Lõi chạy bằng `excel2md serve` (trong core/: `uv run excel2md serve`), nói JSON-RPC 2.0 qua
stdin/stdout. Code: `core/src/excel2md/server/`.

## Vận chuyển
- Khung tin nhắn giống LSP: `Content-Length: <số byte>\r\n\r\n<JSON UTF-8>`. Header khác (ví dụ
  `Content-Type`) được bỏ qua. Dùng thẳng `StreamMessageReader`/`StreamMessageWriter` của
  `vscode-jsonrpc` (`createMessageConnection(new StreamMessageReader(proc.stdout), new
  StreamMessageWriter(proc.stdin))`).
- stdout CHỈ chứa tin nhắn. Mọi log ra stderr (bật chi tiết: `excel2md -v serve`). Máy chủ
  chuyển fd 1 sang stderr khi khởi động, nên thư viện có lỡ print thì luồng tin nhắn vẫn không hỏng.
- Tham số luôn truyền theo tên (object). Không hỗ trợ gửi theo lô (batch).
- Mỗi request chạy ở một luồng riêng: `ask` dài không chặn `ping`/`convert`/`get_sheet_grid`.
  Response có thể về KHÔNG theo thứ tự gửi.
- Khi khởi động, máy chủ nạp litellm ở luồng nền (~10 giây; tắt bằng `serve --no-preload`).
  `ask` gửi trong lúc này sẽ chờ nạp xong.
- File `.env` được tìm từ thư mục làm việc của tiến trình đi lên. Extension nên đặt `cwd` là
  `core/` hoặc truyền biến môi trường (API key lấy từ SecretStorage) khi spawn.
- Đường dẫn: dùng đường dẫn tuyệt đối. Chỉ số dòng/cột bắt đầu từ 1 giống Excel.
- Cache: Workbook/Document được cache theo (đường dẫn tuyệt đối, mtime, kích thước), giữ tối đa
  16 file. File chưa đổi thì `convert`/`ask`/`get_sheet_grid` không đọc lại.

## Method

### ping
Kiểm tra máy chủ còn sống.
```json
→ {"jsonrpc":"2.0","id":1,"method":"ping"}
← {"jsonrpc":"2.0","id":1,"result":{"name":"excel2md","version":"0.1.0"}}
```

### convert
Chuyển file sang Markdown và ghi ra đĩa.

| Tham số | Kiểu | Mặc định | Ý nghĩa |
|---|---|---|---|
| path | string | (bắt buộc) | file .xlsx/.xlsm/.xls/.csv |
| options.max_rows | int ≥ 1 | 200 | bảng dài hơn thì xuất rút gọn |
| options.include_formulas | bool | false | in công thức cạnh giá trị |
| options.include_hidden | bool | false | xuất cả sheet ẩn |
| out | string | `<tên>.md` cạnh file gốc | file `.md` đích, hoặc thư mục (có sẵn, hoặc đường dẫn không có đuôi `.md`) |

Kết quả: `markdown_path` (tuyệt đối), `warnings` (tiếng Việt), `summary` (số sheet đã xuất, số
bảng, tổng số dòng dữ liệu kể cả dòng tổng), `cached` (true nếu Document lấy từ cache).
```json
→ {"jsonrpc":"2.0","id":2,"method":"convert","params":{"path":"D:\\data\\luong.xlsx","options":{"max_rows":200}}}
← {"jsonrpc":"2.0","id":2,"result":{
    "markdown_path":"D:\\data\\luong.md",
    "warnings":["Bỏ qua sheet ẩn 'Cũ' (bật tùy chọn xuất sheet ẩn để xem)."],
    "summary":{"sheets":1,"tables":1,"rows":5},
    "cached":false}}
```

### ask
Hỏi AI về file. Phương pháp chính (`tools: true`, mặc định) dùng ngữ cảnh gọn + công cụ
`query_table`, không streaming.

| Tham số | Kiểu | Mặc định | Ý nghĩa |
|---|---|---|---|
| path | string | (bắt buộc) | file cần hỏi |
| question | string | (bắt buộc) | câu hỏi, không được trống |
| model | string | `EXCEL2MD_MODEL` (load_config) | cú pháp LiteLLM, ví dụ `gemini/gemini-3.5-flash-lite` |
| tools | bool | true | true: công cụ truy vấn; false: không công cụ, có streaming |
| history | array | [] | để sẵn cho hội thoại nhiều lượt (P11b); HIỆN CHƯA DÙNG |

Notification gửi trong lúc chạy (luôn kèm `request_id` = id của request `ask`):
- `tools: true`: gửi `ask/progress` mỗi lần AI gọi `query_table`. `args` là truy vấn JSON (chuỗi
  không parse được thì giữ dạng chuỗi). `result` là kết quả đã rút gọn: danh sách dài hơn 5 phần tử
  chỉ giữ 5 phần tử đầu kèm `"…"`, thêm `n_rows`/`n_groups`/`n_source_rows` là độ dài thật. Truy
  vấn lỗi thì `result` là `{"error": "..."}` (AI sẽ tự sửa và gọi lại).
- `tools: false`: gửi `ask/chunk` `{request_id, text}` cho từng đoạn chữ; ghép lại được toàn văn.

```json
→ {"jsonrpc":"2.0","id":6,"method":"ask","params":{"path":"D:\\data\\luong.xlsx","question":"Tổng lương cơ bản là bao nhiêu?"}}
← {"jsonrpc":"2.0","method":"ask/progress","params":{"request_id":6,"tool_call":{
    "args":{"sheet":"Lương tháng 11","table":1,"aggregate":{"op":"sum","column":"Lương cơ bản"}},
    "result":{"table":"Sheet Lương tháng 11 / vùng A1:E6","matched_rows":4,
              "aggregate":"sum(Lương cơ bản)","value":55000000.0,
              "source_rows":[2,3,4,5],"n_source_rows":4}}}}
← {"jsonrpc":"2.0","id":6,"result":{
    "text":"Tổng lương cơ bản là **55.000.000** (Sheet Lương tháng 11, các dòng 2, 3, 4, 5).",
    "model":"gemini/gemini-3.5-flash-lite",
    "input_tokens":3370,"output_tokens":85,"elapsed":4.862,
    "tool_calls":[{"args":{...},"result":{...}}],
    "context":{"truncated":false,"tokens":543}}}
```
- `tool_calls`: mọi lần gọi công cụ, cùng dạng `tool_call` của `ask/progress`; rỗng khi `tools: false`.
- `elapsed` (giây) tính từ lúc gọi model, KHÔNG gồm thời gian đọc file hay nạp litellm.
- `context.tokens`: số token ước lượng của ngữ cảnh. `context.truncated`: ngữ cảnh bị rút gọn
  theo ngân sách token (chỉ xảy ra khi `tools: false`).
- Ví dụ streaming: `← {"jsonrpc":"2.0","method":"ask/chunk","params":{"request_id":7,"text":"Tổng lương "}}`.

### get_sheet_grid
Lưới ô GỐC của một sheet (chưa qua tiền xử lý), cho webview xem trước. Đọc được cả sheet ẩn.

| Tham số | Kiểu | Mặc định | Ý nghĩa |
|---|---|---|---|
| path | string | (bắt buộc) | file |
| sheet | string \| int | sheet đầu | tên sheet, hoặc chỉ số (0 là sheet đầu) |
| max_rows | int ≥ 1 | 200 (tối đa 5000) | chỉ trả ô có dòng ≤ max_rows |
| max_cols | int ≥ 1 | 50 (tối đa 500) | chỉ trả ô có cột ≤ max_cols |

Kết quả:
- `cells`: thưa, chỉ gồm ô có dữ liệu. Mỗi ô có `row`, `col`, `ref`, `value` (giá trị JSON; ngày/giờ
  là chuỗi ISO; ô công thức thiếu cache là null), `text` (chữ hiển thị gần đúng theo kiểu VN:
  `1.234.567,50`, `12,5%`, ngày `dd/mm/yyyy`; không mô phỏng ký hiệu tiền/màu), `type` (string |
  number | bool | date | error | unknown). Có thêm `formula` khi ô có công thức, `number_format`
  khi khác General.
- `merged`: ô gộp có góc trên-trái nằm trong giới hạn, dạng `{ref, min_row, min_col, max_row, max_col}`.
- `regions`: vùng do P2 phát hiện trên CẢ sheet, `kind` là `TABLE` hoặc `DESCRIPTION`.
- `truncated`: true nếu sheet lớn hơn max_rows × max_cols.
- `sheets`: danh sách mọi sheet `{name, hidden}`.
```json
→ {"jsonrpc":"2.0","id":3,"method":"get_sheet_grid","params":{"path":"D:\\data\\diem.xlsx","sheet":"Bảng điểm","max_rows":100}}
← {"jsonrpc":"2.0","id":3,"result":{
    "sheet":"Bảng điểm","hidden":false,
    "sheets":[{"name":"Bảng điểm","hidden":false}],
    "n_rows":7,"n_cols":6,"max_rows":100,"max_cols":50,"truncated":false,
    "cells":[{"row":1,"col":1,"ref":"A1","value":"STT","text":"STT","type":"string"},
             {"row":3,"col":3,"ref":"C3","value":15000000,"text":"15.000.000","type":"number","number_format":"#,##0"},
             {"row":3,"col":5,"ref":"E3","value":null,"text":"","type":"unknown","formula":"=C3+D3"}],
    "merged":[{"ref":"A1:A2","min_row":1,"min_col":1,"max_row":2,"max_col":1}],
    "regions":[{"kind":"TABLE","ref":"A1:F7","min_row":1,"min_col":1,"max_row":7,"max_col":6}]}}
```

### shutdown
Dừng nhận request mới (request sau đó nhận lỗi -32004) và trả `null`. Request đang chạy vẫn
được trả lời. Sau đó client gửi notification `exit`.
```json
→ {"jsonrpc":"2.0","id":9,"method":"shutdown"}
← {"jsonrpc":"2.0","id":9,"result":null}
→ {"jsonrpc":"2.0","method":"exit"}
```
Tiến trình thoát với mã 0 nếu đã nhận `shutdown`, ngược lại mã 1. Hết stdin (extension đóng pipe)
cũng làm máy chủ thoát (cùng quy tắc mã thoát).

## Notification client → máy chủ
| Method | Tham số | Ý nghĩa |
|---|---|---|
| `$/cancelRequest` | `{id}` | Hủy request đang chạy. Máy chủ trả NGAY lỗi -32800 cho request đó. Luồng xử lý dừng ở điểm kiểm tra gần nhất (sau mỗi lần gọi công cụ, mỗi đoạn stream) và kết quả muộn bị bỏ. Lời gọi HTTP đang chờ model không cắt ngang được nên có thể vẫn tốn một lượt gọi. id không tồn tại hoặc đã xong thì bỏ qua. `vscode-jsonrpc` tự gửi khi `CancellationToken` bị hủy. |
| `exit` | — | Thoát tiến trình. |
| `$/...` khác | | Bỏ qua (ví dụ `$/setTrace`). |

## Notification máy chủ → client
| Method | Tham số |
|---|---|
| `ask/progress` | `{request_id, tool_call: {args, result}}` |
| `ask/chunk` | `{request_id, text}` |

Sau khi request bị hủy, máy chủ không gửi thêm notification của request đó.

## Mã lỗi
Đối tượng lỗi: `{"code", "message", "data"?}`. `message` bằng tiếng Việt, hiển thị thẳng cho người
dùng. Không bao giờ chứa traceback hay nội dung lỗi gốc của nhà cung cấp AI (có thể chứa key).

| Mã | Tên | Khi nào |
|---|---|---|
| -32700 | Parse error | thân tin nhắn không phải JSON (id = null) |
| -32600 | Invalid request | thiếu `"jsonrpc":"2.0"`, gửi lô, id sai kiểu hoặc trùng id đang chạy |
| -32601 | Method not found | method không tồn tại |
| -32602 | Invalid params | thiếu/sai kiểu tham số, câu hỏi trống, số ≤ 0, sheet không có (`data.sheets` = danh sách tên sheet) |
| -32603 | Internal error | lỗi không lường trước; message chỉ ghi tên lớp lỗi, máy chủ vẫn chạy |
| -32001 | FILE_NOT_FOUND | `path` không tồn tại (`data.path`) |
| -32002 | FILE_UNREADABLE | ReaderError: file hỏng, có mật khẩu, sai định dạng, bị khóa, không phải file… |
| -32003 | AI_ERROR | AIError: chưa cấu hình model, sai API key, hết hạn mức, không kết nối được… |
| -32004 | SERVER_SHUTTING_DOWN | request gửi sau `shutdown` |
| -32005 | FILE_WRITE_ERROR | `convert` không ghi được file .md |
| -32800 | REQUEST_CANCELLED | request bị hủy bằng `$/cancelRequest` (cùng mã LSP) |

```json
← {"jsonrpc":"2.0","id":4,"error":{"code":-32001,"message":"Không tìm thấy file 'D:\\data\\x.xlsx'.","data":{"path":"D:\\data\\x.xlsx"}}}
← {"jsonrpc":"2.0","id":5,"error":{"code":-32003,"message":"API key không hợp lệ hoặc chưa đặt (kiểm tra file .env)."}}
← {"jsonrpc":"2.0","id":6,"error":{"code":-32800,"message":"Yêu cầu đã bị hủy."}}
```

## Thử nhanh
- Test tự động: `uv run pytest tests/test_server.py` (LiteLLM giả, có test subprocess).
- Chạy tay (ask gọi model thật): `uv run python tests/manual_client.py [file] [--model M]
  [--no-tools] [--no-ask] [--question "..."] [--sheet TÊN]`.
