# ExcelMind: Trợ lý AI đọc hiểu file Excel

ExcelMind giúp AI **hiểu đúng** file Excel của người dùng Việt Nam rồi trả lời câu hỏi bằng tiếng Việt,
có dẫn nguồn tới từng dòng. Sản phẩm là một VS Code Extension, chạy trên lõi Python `excel2md`.

Các công cụ chuyển Excel sang văn bản có sẵn (CSV, MarkItDown) chuyển máy móc, nên cấu trúc bị vỡ ở
những chỗ hay gặp trong file thật: ô gộp, tiêu đề nhiều tầng, nhiều bảng trên một sheet, biểu mẫu
hành chính có quốc hiệu và chữ ký, dòng "Tổng cộng" chen giữa dữ liệu, số kiểu `1.500.000`. ExcelMind
tiền xử lý để AI thấy đúng bảng và đúng cột. Mọi phép đếm, tổng và lọc do một công cụ truy vấn chạy
trên dữ liệu đã làm sạch, nên AI không phải tự tính nhẩm.

> Đây là sản phẩm giai đoạn 1 (môn Dự án khoa học), phiên bản 0.1.0.

<!-- Ảnh chụp màn hình tổng quan: xem trước bên trái, khung chat bên phải -->

## Tính năng

- **Đọc** `.xlsx`, `.xls`, `.csv` (tự đoán mã hóa UTF-8/Windows-1258 và dấu phân cách); mọi sheet,
  giá trị, công thức, định dạng số, ô gộp; bỏ qua sheet ẩn (có tùy chọn để xuất).
- **Tiền xử lý thông minh:**
  - tách vùng bảng và vùng mô tả (quốc hiệu, ghi chú, chữ ký); nối lại bảng bị dòng/cột trống cắt rời;
  - làm phẳng tiêu đề nhiều tầng ("Doanh thu - Quý 1 - Tháng 1"); đưa dòng nhóm "I. Khối …" thành cột;
  - chuẩn hóa số, phần trăm, tiền, ngày kiểu Việt Nam; suy ra kiểu cột;
  - đánh dấu dòng tổng để AI không cộng trùng.
- **Markdown kèm schema:** front matter, bảng "Cấu trúc" (kiểu, đơn vị, công thức mẫu), dữ liệu có cột
  "Dòng" là số dòng Excel gốc; bảng lớn được rút gọn kèm thống kê.
- **Hỏi đáp tiếng Việt:** AI gọi công cụ `query_table` (lọc, nhóm, đếm, tổng, trung bình, xếp hạng),
  câu trả lời có mục "Cách tính" và nguồn **(Sheet X, dòng Y)**, bấm vào nguồn để mở đúng dòng.
- **Theo dõi file:** lưu file trong Excel thì Markdown tự cập nhật; chỉ xử lý lại sheet đổi; có thông
  báo và nhật ký thay đổi.
- **Xem trước:** lưới ô gốc (ô gộp, vùng bảng tô màu) đặt cạnh bản Markdown.
- Xử lý file hoàn toàn trên máy; dùng được model chạy cục bộ (Ollama).

## Cài đặt

Xem **[docs/INSTALL.md](docs/INSTALL.md)**. Tóm tắt: cài [uv](https://docs.astral.sh/uv/) →
`uv tool install excel2md-0.1.0-py3-none-any.whl` → cài `excelmind-0.1.0.vsix` vào VS Code → lệnh
**ExcelMind: Đặt API key**.

## Cách dùng

1. **Chuyển đổi:** chuột phải file Excel/CSV trong Explorer (hoặc trên tab) → *Chuyển sang Markdown*.
2. **Xem trước:** chuột phải → *Xem trước*: lưới ô gốc bên trái, Markdown bên phải.
3. **Hỏi đáp:** bấm biểu tượng ExcelMind trên Activity Bar → khung *Hỏi đáp*. Câu hỏi mặc định hỏi về
   file đang mở; có thể chọn file khác. Mỗi câu trả lời hiện các truy vấn đã chạy, mục "Cách tính",
   số token và thời gian. Bấm *Dừng* để ngắt.
   <!-- Ảnh chụp: câu trả lời có Cách tính và liên kết nguồn -->
4. **Theo dõi:** chuột phải → *Bật/tắt theo dõi file này*. Thanh trạng thái hiện số file đang theo dõi
   và giờ đồng bộ gần nhất.
   <!-- Ảnh chụp: thông báo "Đã cập nhật …" -->

Dùng dòng lệnh (không cần VS Code):

```powershell
excel2md convert bao_cao.xlsx                 # ghi bao_cao.md cạnh file gốc
excel2md ask bao_cao.xlsx "Tổng doanh thu tháng 1 là bao nhiêu?" --tools
```

## Cài đặt của extension (Settings)

| Cài đặt | Mặc định | Ý nghĩa |
|---|---|---|
| `excelmind.model` | `gemini/gemini-3.5-flash-lite` | Model theo cú pháp LiteLLM, luôn có tiền tố nhà cung cấp (`gemini/…`, `ollama/…`) |
| `excelmind.useTools` | `true` | AI dùng công cụ truy vấn (phương pháp chính, chính xác hơn; tắt thì trả lời dạng streaming) |
| `excelmind.pythonPath` | trống | Python đã cài `excel2md`. Để trống thì tự tìm: `core/.venv` → `excel2md` trên PATH → `uv run` → `py`/`python` |
| `excelmind.outputDir` | trống | Thư mục ghi `.md`; trống thì ghi cạnh file gốc |
| `excelmind.maxRows` | `200` | Bảng dài hơn thì xuất rút gọn (20 dòng đầu + 5 dòng cuối + thống kê) |
| `excelmind.includeFormulas` | `false` | In công thức cạnh giá trị ô |
| `excelmind.includeHidden` | `false` | Xuất cả sheet ẩn |

## Kiến trúc

```
VS Code Extension (TypeScript, extension/)
  lệnh, menu chuột phải, theo dõi file, webview React (xem trước, khung chat)
        │  JSON-RPC 2.0 qua stdio (docs/RPC.md)
Lõi Python excel2md (core/)
  reader → detect → transform (ô gộp, tiêu đề, làm sạch) → export (Markdown) → ai (hỏi đáp + query_table)
  incremental (hash từng sheet, nhật ký thay đổi), server (máy chủ JSON-RPC)
        │  LiteLLM
Model AI (Gemini, Ollama, …)
```

Chi tiết kiến trúc, mô hình dữ liệu và quy ước ở [docs/PROJECT.md](docs/PROJECT.md).

## Kết quả đánh giá

Bộ dữ liệu tự sinh có 68 file và 352 câu hỏi, đáp án tính bằng code. Các file mô phỏng nhiều kiểu
trình bày: ô gộp, tiêu đề nhiều tầng, nhiều bảng, biểu mẫu, dòng tổng, số kiểu Việt Nam, nhiễu, file
lớn, CSV, `.xls`. Kết quả dưới đây trên **split test (46 file, 240 câu)**, cùng model
`gemini/gemini-3.5-flash-lite`, temperature 0, cùng system prompt; chỉ khác dữ liệu đưa vào.

| Phương pháp | Test đúng | Token vào TB | Token vào TB, file lớn |
|---|---|---|---|
| CSV thô | 88,8% | 7.484 | 92.883 |
| MarkItDown | 89,6% | 7.778 | 92.957 |
| ExcelMind (không công cụ) | 89,2% | 2.772 | 9.634 |
| **ExcelMind + truy vấn (phương pháp chính)** | **99,2% (238/240)** | **5.879** | **5.237** |
| CSV thô + cùng công cụ truy vấn (đối chứng) | 86,2% | 28.763 | 273.990 |

- Phương pháp chính hơn CSV thô, MarkItDown và đối chứng có ý nghĩa thống kê (McNemar, p < 0,001).
- Cùng công cụ truy vấn nhưng chạy trên dữ liệu thô chỉ đạt 86,2%. Phần xử lý cấu trúc là điều kiện để
  truy vấn có ích.
- Với file lớn (khoảng 1.500 dòng), phương pháp chính dùng khoảng 1/18 số token so với gửi nguyên file.

**Giới hạn của kết quả:**
- Dữ liệu và câu hỏi là **tổng hợp** (sinh bằng code), chưa có câu hỏi trên file thật của người dùng.
- Chỉ đo **một model** (Gemini Flash-Lite); Gemini ở temperature 0 vẫn dao động khoảng ±2–4 câu giữa
  các lần chạy.
- Split test đã được đo ở các lượt trước; các lần sửa thuật toán chỉ chỉnh trên dev, nhưng hướng sửa
  có biết lỗi của lượt test trước.
- Ở **file nhỏ**, phương pháp chính **tốn token hơn** gửi nguyên file (trung vị 4.738 so với 1.824
  token), vì cần ít nhất 2 lượt gọi model và khoảng 1.500–2.000 token cố định cho prompt và mô tả
  công cụ. Phương pháp này cũng không trả lời từng phần (streaming).

Số liệu đầy đủ: [docs/PROGRESS.md](docs/PROGRESS.md), [eval/analysis.ipynb](eval/analysis.ipynb),
`eval/results/2026-12-07_gemini-3.5-flash-lite.csv`.

## Hạn chế

- `query_table` truy vấn một bảng mỗi lần; câu hỏi cần gộp mọi bảng của một sheet nhiều bảng có thể
  bị sót (2/240 câu test sai vì lý do này).
- Phát hiện cấu trúc dựa trên heuristic: bảng xoay ngang, hai bảng đặt sát nhau không có dòng/cột
  trống, tiêu đề nhiều tầng không có ô gộp trong CSV chưa xử lý đúng.
- Không tự tính công thức thiếu giá trị lưu sẵn (file do chương trình khác sinh, chưa mở bằng Excel).
- Chưa hỗ trợ `.ods`, `.xlsb`, comment, named range, bảng Excel (ListObject).
- Khi hỏi đáp, phần cấu trúc bảng, vài dòng mẫu và kết quả truy vấn được gửi tới model đã chọn (Gemini
  thì đi qua máy chủ Google). Dùng Ollama nếu dữ liệu không được rời máy.
- Theo dõi file có thể không hoạt động trên ổ mạng, OneDrive chỉ online, WSL.
- Chỉ thử trên Windows.

## Hướng phát triển (giai đoạn 2: khóa luận)

- Ra lệnh cho AI **sửa** file Excel (thêm cột, tính lại, định dạng), có xem trước thay đổi.
- Tự động phân tích và tóm tắt file; truy vấn gộp nhiều bảng, nhiều sheet; xử lý file rất lớn bằng
  truy vấn thay vì đưa vào ngữ cảnh.
- Đánh giá trên file thật và câu hỏi thật của người dùng; thêm model mạnh hơn và model chạy cục bộ.
- Tích hợp vào ứng dụng quản lý file (VS Code extension) của nhóm khác; chạy trên web (code-server).

## Phát triển

Cần [uv](https://docs.astral.sh/uv/) và Node.js LTS.

```powershell
cd "<repo>\core"
uv sync
uv run pytest; uv run ruff check .
uv run --group eval pytest ../eval/tests

cd "<repo>\extension"
npm install; npm --prefix webview install
npm run lint; npm run build; npm test
```

Bấm F5 ở thư mục gốc repo để chạy extension. Kịch bản demo ở [docs/DEMO.md](docs/DEMO.md), danh sách
kiểm tra tay ở [docs/MANUAL_TEST.md](docs/MANUAL_TEST.md). Muốn chạy `excel2md ask` bằng dòng lệnh, chép
`core/.env.example` thành `core/.env` rồi điền model và API key (file `.env` không được commit).

## Giấy phép

[MIT](LICENSE)
