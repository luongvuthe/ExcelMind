# ExcelMind cho VS Code

Trợ lý AI đọc hiểu file Excel bằng tiếng Việt. ExcelMind tiền xử lý file `.xlsx` / `.xls` / `.csv`
(tách vùng bảng, xử lý ô gộp, làm phẳng tiêu đề nhiều tầng, chuẩn hóa số và ngày kiểu Việt Nam,
đánh dấu dòng tổng), xuất Markdown kèm schema, rồi cho AI trả lời câu hỏi có dẫn nguồn
**(Sheet X, dòng Y)**. Mọi phép đếm, tổng và lọc do công cụ truy vấn chạy trên dữ liệu đã làm sạch,
nên AI không phải tự tính nhẩm.

> Extension cần lõi Python `excel2md` cài trên máy. Xem
> [hướng dẫn cài đặt](https://github.com/luongvuthe/ExcelMind/blob/main/docs/INSTALL.md).

## Tính năng

- **Chuyển sang Markdown**: chuột phải file Excel/CSV trong Explorer, chọn *Chuyển sang Markdown*.
  File `.md` kèm schema (kiểu cột, đơn vị, công thức mẫu, dòng tổng) được ghi cạnh file gốc
  (hoặc vào `excelmind.outputDir`). ExcelMind không ghi đè file `.md` mà nó không tạo ra.
- **Xem trước**: lưới ô gốc (ô gộp, vùng bảng và vùng mô tả được tô màu) đặt cạnh bản Markdown.
- **Theo dõi file**: *Bật/tắt theo dõi file này*. Mỗi lần lưu file trong Excel, ExcelMind tự cập
  nhật Markdown, chỉ xử lý lại sheet thay đổi và ghi nhật ký `<tên>.changelog.md`.
- **Khung chat "Hỏi đáp"** (biểu tượng ExcelMind trên Activity Bar):
  - hỏi bằng tiếng Việt về file đang mở hoặc vừa chuyển đổi;
  - xem từng bước truy vấn AI đã chạy và mục "Cách tính";
  - bấm vào nguồn "(Sheet X, dòng Y)" để mở bản xem trước tại đúng dòng;
  - dừng câu trả lời bất cứ lúc nào;
  - hội thoại được giữ khi tải lại cửa sổ.

<!-- Ảnh chụp màn hình: khung chat và liên kết nguồn -->

## Lệnh

| Lệnh (Command Palette, gõ "ExcelMind") | Việc làm |
|---|---|
| Chuyển sang Markdown | Xuất `.md` cho một hoặc nhiều file |
| Xem trước | Mở lưới ô gốc và bản Markdown |
| Bật/tắt theo dõi file này | Tự cập nhật khi file được lưu |
| Đặt API key | Lưu key của nhà cung cấp AI vào SecretStorage của VS Code |
| Mở nhật ký | Mở Output "ExcelMind" |
| Khởi động lại máy chủ | Khởi động lại lõi Python |

## Cài đặt (Settings)

| Cài đặt | Mặc định | Ý nghĩa |
|---|---|---|
| `excelmind.model` | `gemini/gemini-3.5-flash-lite` | Model theo cú pháp LiteLLM, luôn ghi kèm tiền tố nhà cung cấp (`gemini/…`, `ollama/…`) |
| `excelmind.useTools` | `true` | Cho AI dùng công cụ truy vấn `query_table` (chính xác hơn, nhưng không trả lời từng phần) |
| `excelmind.pythonPath` | trống | Python đã cài `excel2md`. Để trống thì tự tìm: `core/.venv` → lệnh `excel2md` trên PATH → `uv run` → `py`/`python` |
| `excelmind.outputDir` | trống | Thư mục ghi file `.md`. Để trống thì ghi cạnh file gốc |
| `excelmind.maxRows` | `200` | Bảng dài hơn số dòng này thì xuất bản rút gọn kèm thống kê |
| `excelmind.includeFormulas` | `false` | In công thức cạnh giá trị ô |
| `excelmind.includeHidden` | `false` | Xuất cả sheet ẩn |

## Dữ liệu và quyền riêng tư

- Việc đọc và xử lý file chạy hoàn toàn trên máy.
- Khi hỏi đáp, phần mô tả cấu trúc bảng, vài dòng mẫu và kết quả truy vấn được gửi tới model AI đã
  chọn. Với Gemini, dữ liệu này đi qua máy chủ Google. Muốn giữ dữ liệu trên máy thì dùng Ollama
  (`ollama/<model>`).
- API key chỉ lưu trong SecretStorage của VS Code, không ghi ra file và không ghi vào nhật ký.
- Thư mục `.excel2md/` cạnh file `.md` chứa bản chép giá trị ô, dùng để so sánh thay đổi. Thư mục
  này có sẵn `.gitignore` để không bị commit nhầm.

## Yêu cầu

- VS Code 1.105 trở lên.
- Lõi `excel2md` 0.1.0 (Python 3.12), cài bằng `uv tool install`.
- API key Gemini (miễn phí tại Google AI Studio), hoặc Ollama chạy trên máy.

## Giấy phép

MIT
