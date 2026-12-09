# Bài thuyết trình: ExcelMind — Trợ lý AI đọc hiểu file Excel

Thời lượng dự kiến: khoảng 20 phút (15 phút nói + 5 phút demo), sau đó hỏi đáp.
Mỗi phần gồm: **Slide** (nội dung nên đặt lên màn hình) và **Lời nói** (đọc hoặc nói theo ý).
Phần demo đi theo kịch bản chi tiết ở [DEMO.md](DEMO.md).

| # | Phần | Thời gian |
|---|---|---|
| 1 | Mở đầu | 0:30 |
| 2 | Vấn đề | 1:30 |
| 3 | Vì sao công cụ có sẵn chưa đủ | 1:15 |
| 4 | Mục tiêu và phạm vi | 1:00 |
| 5 | Ý tưởng giải pháp | 1:00 |
| 6 | Kiến trúc tổng thể | 1:15 |
| 7 | Chuỗi tiền xử lý | 2:30 |
| 8 | Markdown kèm schema | 1:00 |
| 9 | Hỏi đáp AI và công cụ truy vấn | 2:00 |
| 10 | VS Code Extension | 1:15 |
| 11 | Demo trực tiếp | 5:00 |
| 12 | Phương pháp đánh giá | 1:15 |
| 13 | Kết quả | 2:00 |
| 14 | Hành trình cải tiến qua ba lượt đo | 1:15 |
| 15 | Hạn chế | 1:00 |
| 16 | Hướng phát triển | 0:45 |
| 17 | Kết luận | 0:30 |

---

## 1. Mở đầu (0:30)

**Slide:**
- ExcelMind — Trợ lý AI đọc hiểu file Excel
- Môn Dự án khoa học · Giai đoạn 1 · Phiên bản 0.1.0
- Tên người trình bày, lớp, giảng viên hướng dẫn

**Lời nói:**
> Kính chào thầy cô và các bạn. Hôm nay em xin trình bày dự án ExcelMind, một trợ lý AI giúp đọc
> hiểu file Excel và trả lời câu hỏi bằng tiếng Việt, có dẫn nguồn tới từng dòng dữ liệu. Sản phẩm
> là một extension cho VS Code, chạy trên một lõi xử lý viết bằng Python. Bài trình bày gồm: vấn đề,
> giải pháp, kiến trúc, demo, kết quả đánh giá, và những gì còn hạn chế.

---

## 2. Vấn đề (1:30)

**Slide:**
- Excel là công cụ dữ liệu phổ biến nhất ở văn phòng Việt Nam
- Muốn hỏi "tổng doanh thu tháng 1 của Miền Bắc?" → phải biết lọc, SUMIFS, pivot
- Hỏi thẳng AI (ChatGPT, Gemini…) thì sao? File thật **không phải bảng sạch**:
  - ô gộp, tiêu đề nhiều tầng
  - nhiều bảng trên một sheet, quốc hiệu, ghi chú, chữ ký
  - dòng "Cộng khu vực", "Tổng cộng" chen giữa dữ liệu
  - số kiểu Việt Nam `1.500.000`, ngày `dd/mm/yyyy`

**Lời nói:**
> Excel có mặt ở gần như mọi văn phòng. Nhưng để trả lời một câu đơn giản như "tổng doanh thu tháng 1
> của khu vực Miền Bắc là bao nhiêu", người dùng phải biết lọc dữ liệu hoặc viết công thức SUMIFS.
>
> Ý tưởng tự nhiên là đưa file cho AI rồi hỏi. Vấn đề là AI không đọc được file Excel trực tiếp: file
> phải được chuyển thành văn bản trước. Và file Excel thật ở Việt Nam rất ít khi là một bảng sạch
> bắt đầu ở ô A1. Báo cáo có quốc hiệu ở đầu, tiêu đề cột gộp ba tầng, dòng "Cộng khu vực" chen giữa,
> số viết theo kiểu Việt Nam với dấu chấm phân cách hàng nghìn. Nếu phần chuyển đổi làm vỡ những cấu
> trúc này, AI sẽ đọc sai ngay từ đầu, dù model có giỏi đến đâu.

---

## 3. Vì sao công cụ có sẵn chưa đủ (1:15)

**Slide:** ví dụ file `18_doanh_thu.xlsx` (ảnh chụp Excel bên trái, bản CSV thô bên phải)
- Bảng bắt đầu ở D4, không phải A1
- Tiêu đề 3 tầng: Doanh thu → Quý 1 → Tháng 1
- 4 dòng tổng chen giữa
- CSV / MarkItDown: chuyển **máy móc** từng ô → mất quan hệ "Tháng 1 thuộc Quý 1", dòng tổng lẫn
  vào dữ liệu

**Lời nói:**
> Hiện đã có các công cụ chuyển Excel sang văn bản, ví dụ xuất CSV hay thư viện MarkItDown của
> Microsoft. Nhưng chúng chuyển máy móc: ô nào ra ô đó. Với file này, CSV không cho AI biết "Tháng 1"
> nằm dưới "Quý 1"; dòng "Cộng khu vực Miền Bắc" trông giống hệt một chi nhánh, nên khi AI cộng cột
> thì dễ cộng trùng. Đó là khoảng trống mà ExcelMind nhắm tới: **tiền xử lý để AI hiểu đúng cấu
> trúc**, và quan trọng hơn, **chứng minh bằng số liệu** rằng cách làm này giúp AI trả lời đúng hơn.

---

## 4. Mục tiêu và phạm vi (1:00)

**Slide:**
- Mục tiêu giai đoạn 1: AI **đọc hiểu chính xác** file Excel
  - Excel → tiền xử lý → Markdown kèm schema → hỏi đáp tiếng Việt có dẫn nguồn
  - Đóng gói thành VS Code Extension
  - Đánh giá thực nghiệm, so với CSV thô và MarkItDown
- Không làm ở giai đoạn 1: AI sửa file, tự động phân tích, chạy code tùy ý
- Giai đoạn 2 (khóa luận): sửa Excel bằng lệnh, phân tích tự động, bản web

**Lời nói:**
> Dự án chia hai giai đoạn. Giai đoạn 1, trong môn học này, tập trung vào một việc: làm cho AI đọc
> hiểu đúng file Excel. Đầu ra là một extension VS Code dùng được thật, kèm một bộ đánh giá định
> lượng. Những việc như ra lệnh cho AI sửa file hay tự động phân tích được để dành cho giai đoạn 2.
> Em giới hạn phạm vi như vậy để có thể làm kỹ và đo được.

---

## 5. Ý tưởng giải pháp (1:00)

**Slide:** ba ý chính
1. **Hiểu cấu trúc trước khi hỏi**: tìm bảng, làm phẳng tiêu đề, làm sạch số, đánh dấu dòng tổng
2. **AI không tính nhẩm**: AI gọi công cụ truy vấn `query_table`, Python tính trên dữ liệu đã làm sạch
3. **Minh bạch**: mọi câu trả lời có "Cách tính" và nguồn (Sheet X, dòng Y), bấm vào là tới đúng dòng

**Lời nói:**
> Giải pháp dựa trên ba ý. Thứ nhất, hiểu cấu trúc file trước khi đưa cho AI. Thứ hai, không bắt AI
> tự cộng trừ: model ngôn ngữ đọc giỏi nhưng tính nhẩm hay sai, nên AI chỉ việc mô tả truy vấn, còn
> phép đếm, tổng, lọc do Python thực hiện. Thứ ba, người dùng phải kiểm tra được: câu trả lời luôn
> ghi rõ đã tính thế nào và lấy từ dòng nào của file gốc.

---

## 6. Kiến trúc tổng thể (1:15)

**Slide:**
```
VS Code Extension (TypeScript)
  lệnh, menu chuột phải, theo dõi file, webview React (xem trước, khung chat)
        │  JSON-RPC 2.0 qua stdio
Lõi Python excel2md
  reader → detect → transform → export (Markdown) → ai (hỏi đáp + query_table)
  incremental (cập nhật từng phần), server (máy chủ JSON-RPC)
        │  LiteLLM
Model AI (Gemini, hoặc Ollama chạy trên máy)
```

**Lời nói:**
> Hệ thống có hai phần. Lõi xử lý viết bằng Python, gọi là excel2md, gồm một chuỗi các bước: đọc
> file, phát hiện vùng bảng, biến đổi, xuất Markdown, và hỏi đáp AI. Mỗi bước là một gói riêng, nhận
> đầu ra của bước trước và được kiểm thử độc lập. Lõi dùng được ngay từ dòng lệnh.
>
> Phần thứ hai là extension VS Code viết bằng TypeScript, giao diện dùng React. Hai phần nói chuyện
> qua giao thức JSON-RPC 2.0 trên stdio, cùng kiểu với Language Server Protocol mà VS Code vẫn dùng.
> AI được gọi qua thư viện LiteLLM, nên đổi model chỉ là đổi một dòng cấu hình; có thể dùng Gemini
> hoặc một model chạy hoàn toàn trên máy bằng Ollama khi dữ liệu không được phép rời máy.

---

## 7. Chuỗi tiền xử lý (2:30)

**Slide:** 4 bước, mỗi bước một hình minh họa nhỏ
1. **Đọc (reader)**: `.xlsx`, `.xls`, `.csv`; giá trị, công thức, định dạng số, ô gộp, sheet ẩn;
   CSV tự đoán mã hóa (UTF-8 / Windows-1258) và dấu phân cách
2. **Phát hiện vùng (detect)**: ma trận ô có dữ liệu → gán nhãn vùng liên thông (`scipy.ndimage.label`)
   → phân loại BẢNG / MÔ TẢ → nối mảnh bảng bị dòng/cột trống cắt rời
3. **Biến đổi (transform)**:
   - điền giá trị ô gộp, làm phẳng tiêu đề nhiều tầng ("Doanh thu - Quý 1 - Tháng 1")
   - dòng nhóm "I. Khối Đào tạo" → cột "Nhóm"
   - chuẩn hóa số, phần trăm, tiền, ngày kiểu Việt Nam; suy ra kiểu cột
   - đánh dấu dòng tổng (theo nhãn, theo công thức SUM, theo dạng "Cộng …")
4. **Xuất (export)**: Markdown kèm schema

**Lời nói:**
> Đây là phần cốt lõi. Bước đọc lấy ra mọi thông tin của ô, kể cả công thức và ô gộp; với CSV tiếng
> Việt, chương trình tự đoán mã hóa vì nhiều file cũ vẫn lưu bằng Windows-1258.
>
> Bước phát hiện vùng coi sheet như một bức ảnh: ô có dữ liệu là điểm sáng, rồi dùng thuật toán gán
> nhãn vùng liên thông của thư viện xử lý ảnh scipy để tìm các khối. Mỗi khối được phân loại là bảng
> hay là vùng mô tả như quốc hiệu, ghi chú, chữ ký. Trong file thật, một bảng hay bị một dòng hoặc
> cột trống cắt làm đôi, nên có thêm bước nối mảnh dựa trên kiểu dữ liệu của các cột.
>
> Bước biến đổi giải quyết ô gộp và tiêu đề nhiều tầng: ba tầng tiêu đề được ghép thành một tên cột
> phẳng. Số và ngày được chuẩn hóa: "1.500.000" thành số 1500000, "15/03/2025" thành ngày ISO.
> Quan trọng nhất là đánh dấu dòng tổng, để không ai, kể cả AI, cộng trùng.

---

## 8. Markdown kèm schema (1:00)

**Slide:** đoạn Markdown thật sinh từ `18_doanh_thu.xlsx` (rút gọn)
```markdown
# Sheet: Doanh thu
> Thông tin mô tả: BÁO CÁO DOANH THU CÁC CHI NHÁNH 6 THÁNG ĐẦU NĂM 2025

## Bảng 1 (vùng D4:N38)
Cấu trúc:
| Cột | Kiểu | Ghi chú |
| Khu vực | text | |
| Doanh thu 6 tháng đầu năm 2025 (triệu đồng) - Quý 1 - Tháng 1 | integer | |
| Doanh thu 6 tháng đầu năm 2025 (triệu đồng) - Tổng 6 tháng | integer | công thức: =H{r}+I{r}+…+M{r} |

Dữ liệu: (32 dòng, dòng 17, 25, 37, 38 là dòng tổng)
| Dòng | Khu vực | Chi nhánh | … | Tháng 1 | … |
| 7 | Miền Bắc | Chi nhánh Cầu Giấy | … | 341 | … |
```

**Lời nói:**
> Đây là kết quả thật của chương trình với file vừa xem. Tiêu đề báo cáo được tách thành dòng mô tả.
> Mỗi bảng có phần "Cấu trúc" ghi tên cột, kiểu dữ liệu và cả công thức mẫu, nên AI biết cột "Tổng
> 6 tháng" là cộng của sáu tháng. Dòng tổng được nêu tên rõ. Cột "Dòng" đầu tiên giữ số dòng trong
> Excel gốc, đây là cơ sở để dẫn nguồn. Bảng quá lớn thì xuất rút gọn: 20 dòng đầu, 5 dòng cuối và
> bảng thống kê từng cột số.

---

## 9. Hỏi đáp AI và công cụ truy vấn (2:00)

**Slide:**
- Ngữ cảnh gửi AI: cấu trúc mọi bảng + 5 dòng mẫu + giá trị các cột phân loại (gọn, gần như không
  phụ thuộc số dòng)
- AI gọi công cụ `query_table` (JSON):
  ```json
  {"sheet": "Doanh thu", "table": 1,
   "filters": [{"column": "Khu vực", "op": "=", "value": "Miền Bắc"}],
   "aggregate": {"op": "sum", "column": "… - Quý 1 - Tháng 1"}}
  ```
- Python chạy trên dữ liệu đã làm sạch, **tự bỏ dòng tổng**, trả kết quả kèm số dòng nguồn
- Tối đa 5 lượt truy vấn; **không chạy code tùy ý**
- Câu trả lời: kết quả + "Cách tính" + (Sheet X, dòng Y)

**Lời nói:**
> Với hỏi đáp, em không gửi toàn bộ dữ liệu cho AI. AI chỉ nhận cấu trúc của mọi bảng, vài dòng mẫu
> và danh sách giá trị của các cột phân loại, ví dụ Khu vực có Miền Bắc, Miền Trung, Miền Nam. Từ đó
> AI viết một truy vấn JSON: lọc khu vực Miền Bắc, tính tổng cột Tháng 1. Python chạy truy vấn trên
> dữ liệu đã làm sạch, tự loại dòng tổng, và trả về kết quả cùng số dòng nguồn. AI có thể truy vấn
> nhiều lần, tối đa năm lượt, rồi viết câu trả lời.
>
> Công cụ này chỉ hỗ trợ một tập phép có giới hạn: lọc, nhóm, đếm, tổng, trung bình, min, max,
> trung vị, sắp xếp. Em chủ động không cho AI sinh và chạy code Python hay SQL tùy ý, vì lý do an
> toàn. Một lợi ích nữa: vì ngữ cảnh không chứa toàn bộ dữ liệu, file 1.500 dòng cũng chỉ tốn khoảng
> 5.000 token.

---

## 10. VS Code Extension (1:15)

**Slide:** ảnh chụp màn hình
- Chuột phải file Excel → **Chuyển sang Markdown** / **Xem trước**
- Xem trước: lưới ô gốc (ô gộp, vùng bảng tô màu) cạnh bản Markdown
- Khung **Hỏi đáp**: chọn file, xem từng bước truy vấn, "Cách tính", số token, nút Dừng; bấm nguồn →
  cuộn tới đúng dòng
- **Theo dõi file**: lưu trong Excel → Markdown tự cập nhật, chỉ xử lý lại sheet thay đổi, có nhật ký
- API key lưu trong SecretStorage của VS Code, không ghi ra file

**Lời nói:**
> Toàn bộ lõi được đưa vào VS Code. Người dùng chuột phải file Excel để chuyển đổi hoặc xem trước;
> màn hình xem trước đặt lưới ô gốc cạnh bản Markdown để thấy chương trình đã hiểu file thế nào. Khung
> hỏi đáp hiện từng truy vấn AI đã chạy, và nguồn trong câu trả lời là liên kết: bấm vào thì bảng xem
> trước cuộn tới và tô sáng đúng dòng.
>
> Chức năng theo dõi file: khi người dùng sửa và lưu trong Excel, extension tự cập nhật, nhưng chỉ
> xử lý lại sheet có thay đổi nhờ so mã băm từng sheet, và ghi nhật ký kiểu "Sheet Doanh thu, thêm 3
> dòng". Em sẽ demo ngay sau đây.

---

## 11. Demo trực tiếp (5:00)

Làm theo bảng kịch bản trong [DEMO.md](DEMO.md). Tóm tắt lời dẫn:

1. **Vấn đề** — mở `18_doanh_thu.xlsx` trong Excel: "Đây là file có tiêu đề ba tầng và dòng cộng
   chen giữa."
2. **Xem trước** — chuột phải → *Xem trước*: "Bên trái là lưới gốc, vùng bảng D4:N38 được tô màu.
   Bên phải là Markdown: tên cột đã được làm phẳng, dòng 17, 25, 37, 38 được nhận là dòng tổng."
3. **Hỏi đáp** — hỏi *"Tổng doanh thu tháng 1 của khu vực Miền Bắc là bao nhiêu?"* → **5.737 triệu
   đồng**. "Thầy cô nhìn mục Cách tính: AI lọc Khu vực = Miền Bắc, tính tổng cột Tháng 1, dòng 7 đến
   16. Dòng 17 là dòng cộng nên không bị tính trùng." Bấm liên kết nguồn.
   Hỏi tiếp *"Còn Miền Nam thì sao?"* → **4.955**: "AI hiểu câu hỏi nối tiếp."
4. **File lớn** — chọn `38_bang_luong.xlsx` (1.593 dòng). Hỏi *"Có bao nhiêu nhân viên thuộc phòng
   Kế toán có số ngày công dưới 23,5?"* → **76**. "Chỉ khoảng 6.000 token; gửi nguyên file thì khoảng
   133.000 token. Trong đánh giá, CSV thô trả lời 61 và MarkItDown trả lời 53, đều sai."
5. **Theo dõi file** — bật theo dõi, sửa ô H7 trong Excel từ 341 thành 1341, Ctrl+S → thông báo
   "Đã cập nhật…"; hỏi lại câu ở bước 3 → **6.737**.

Trong lúc chờ AI trả lời (5–25 giây), giải thích các bước truy vấn đang hiện trên màn hình.
Sự cố (mất mạng, hết hạn mức, máy chủ lỗi): xem mục "Phương án dự phòng" trong DEMO.md.

---

## 12. Phương pháp đánh giá (1:15)

**Slide:**
- Bộ dữ liệu tự sinh bằng code: **68 file, 352 câu hỏi**, đáp án tính bằng code (không phụ thuộc
  vào hệ thống được đánh giá)
- 6 lĩnh vực (doanh thu, lương, khảo sát…), 16 kiểu bố cục: ô gộp, tiêu đề nhiều tầng, nhiều bảng,
  biểu mẫu, dòng tổng, số kiểu VN, nhiễu, file lớn, CSV, `.xls`, sheet ẩn…
- 6 loại câu hỏi: tra cứu, tổng hợp, đếm, so sánh, lọc, liên sheet
- Chia **dev** (để chỉnh) / **test** (46 file, 240 câu, để báo cáo)
- Cùng model `gemini-3.5-flash-lite`, temperature 0, cùng system prompt; **chỉ khác dữ liệu đưa vào**
- Chấm tự động theo sai số; kiểm định thống kê **McNemar**

**Lời nói:**
> Để chứng minh bằng số liệu, em xây dựng bộ dữ liệu đánh giá riêng: 68 file Excel và 352 câu hỏi,
> sinh bằng code với seed cố định nên tái lập được. Đáp án tính trực tiếp từ dữ liệu gốc, và bộ sinh
> dữ liệu không dùng chung code với hệ thống được đánh giá, để tránh tự chấm cho mình. Các file mô
> phỏng đủ kiểu bố cục hay gặp, kể cả file .xls lưu bằng Excel thật.
>
> Dữ liệu chia làm hai phần: phần dev dùng để chỉnh thuật toán, phần test dùng để báo cáo. Mọi phương
> pháp dùng cùng một model, cùng nhiệt độ 0, cùng câu lệnh hệ thống; khác nhau duy nhất ở dữ liệu
> đưa vào. Em dùng kiểm định McNemar để xem chênh lệch có ý nghĩa thống kê hay không.

---

## 13. Kết quả (2:00)

**Slide:** bảng kết quả trên split test (240 câu) + biểu đồ `eval/results/chart_2026-12-07_*`

| Phương pháp | Test đúng | Token vào TB | Token vào TB, file lớn |
|---|---|---|---|
| CSV thô | 88,8% | 7.484 | 92.883 |
| MarkItDown | 89,6% | 7.778 | 92.957 |
| ExcelMind (không công cụ) | 89,2% | 2.772 | 9.634 |
| **ExcelMind + truy vấn** | **99,2% (238/240)** | **5.879** | **5.237** |
| CSV thô + cùng công cụ truy vấn | 86,2% | 28.763 | 273.990 |

- Hơn CSV thô, MarkItDown và đối chứng có ý nghĩa thống kê (McNemar, p < 0,001)
- File lớn (~1.500 dòng): dùng khoảng **1/18 token** so với gửi nguyên file

**Lời nói:**
> Đây là kết quả chính. Hai phương pháp phổ biến, CSV thô và MarkItDown, đúng khoảng 89%. Phương pháp
> chính của ExcelMind, tiền xử lý kết hợp công cụ truy vấn, đúng 238 trên 240 câu, tức 99,2%. Chênh
> lệch có ý nghĩa thống kê với p nhỏ hơn 0,001.
>
> Dòng cuối là thí nghiệm em thấy quan trọng nhất: đưa **cùng công cụ truy vấn** cho dữ liệu thô, không
> qua tiền xử lý. Kết quả chỉ 86,2%, còn thấp hơn không dùng công cụ, và tốn token gấp gần năm lần.
> Nghĩa là công cụ truy vấn chỉ có ích khi dữ liệu đã được hiểu đúng cấu trúc: nếu không tách đúng
> bảng và tên cột, AI viết truy vấn cũng sai. Phần tiền xử lý chính là đóng góp quyết định.
>
> Về chi phí: với file lớn khoảng 1.500 dòng, phương pháp chính chỉ cần khoảng 5.000 token mỗi câu,
> bằng khoảng một phần mười tám so với gửi nguyên file.
>
> Hai câu sai còn lại đều là câu hỏi cần gộp nhiều bảng trên cùng sheet, trong khi công cụ truy vấn
> mỗi lần chỉ xét một bảng.

---

## 14. Hành trình cải tiến qua ba lượt đo (1:15)

**Slide:**
| Lượt | Thay đổi | ExcelMind trên test |
|---|---|---|
| 1 (P7b) | Chỉ tiền xử lý + Markdown | 84,2%, **thấp hơn** baseline; file nhiễu chỉ 70,6% |
| 2 (P7c) | Nối mảnh bảng, nhận dòng tổng nhóm, thêm công cụ truy vấn | 89,2% không công cụ; 100% có công cụ |
| 3 (P7d) | Ngữ cảnh gọn cho chế độ công cụ, thêm thí nghiệm đối chứng | **99,2%**, token file lớn giảm từ ~29.000 còn ~5.200 |

**Lời nói:**
> Kết quả này không có ngay từ đầu. Ở lượt đo đầu tiên, ExcelMind chỉ đúng 84,2%, thấp hơn cả CSV
> thô. Phân tích lỗi cho thấy hai nguyên nhân: bước phát hiện vùng cắt rời bảng trong file có nhiễu,
> và AI tính nhẩm sai khi phải cộng hay đếm nhiều dòng. Em sửa bước nối mảnh bảng, thêm nhận diện dòng
> cộng nhóm, và thêm công cụ truy vấn. Lượt ba, em thu gọn ngữ cảnh để giảm token và thêm thí nghiệm
> đối chứng để tách riêng đóng góp của tiền xử lý.
>
> Em muốn nhấn mạnh: mọi chỉnh sửa được thực hiện trên tập dev, nhưng hướng sửa có biết lỗi của tập
> test lượt trước. Vì vậy test lượt 2 và 3 không còn hoàn toàn "sạch"; em ghi rõ điều này trong báo
> cáo.

---

## 15. Hạn chế (1:00)

**Slide:**
- Dữ liệu và câu hỏi là **tổng hợp**, chưa có câu hỏi trên file thật của người dùng
- Chỉ đo **một model**; Gemini ở temperature 0 vẫn dao động ±2–4 câu giữa các lần chạy
- File nhỏ: chế độ công cụ **tốn token hơn** gửi nguyên file (trung vị 4.738 so với 1.824), không
  trả lời dạng streaming
- `query_table` truy vấn một bảng mỗi lần
- Phát hiện cấu trúc dựa trên heuristic: bảng xoay ngang, hai bảng sát nhau chưa xử lý đúng
- Chưa tự tính công thức thiếu giá trị lưu sẵn; chưa hỗ trợ `.ods`, `.xlsb`, named range
- Dùng Gemini thì cấu trúc và vài dòng mẫu đi qua máy chủ Google (dùng Ollama nếu cần giữ dữ liệu)

**Lời nói:**
> Em xin nói rõ các hạn chế. Quan trọng nhất là bộ câu hỏi được sinh bằng code, nên con số 99% phản
> ánh đúng các dạng câu hỏi mà công cụ hỗ trợ; trên câu hỏi thật của người dùng, kết quả có thể thấp
> hơn. Em mới đo trên một model. Với file nhỏ, phương pháp chính lại tốn token hơn vì cần ít nhất hai
> lượt gọi model. Và phần nhận diện cấu trúc vẫn dựa trên luật, nên còn những bố cục chưa xử lý được.

---

## 16. Hướng phát triển (0:45)

**Slide:** giai đoạn 2 (khóa luận)
- Ra lệnh cho AI **sửa** file Excel, có xem trước thay đổi
- Tự động phân tích, tóm tắt; truy vấn gộp nhiều bảng, nhiều sheet
- Đánh giá trên file thật, câu hỏi thật; thêm model mạnh hơn và model chạy cục bộ
- Tích hợp vào ứng dụng quản lý file của nhóm khác; chạy trên web (code-server)

**Lời nói:**
> Giai đoạn tiếp theo sẽ đi từ "đọc" sang "làm": cho AI sửa file theo lệnh, tự động phân tích, và
> truy vấn gộp nhiều bảng để giải quyết đúng loại lỗi còn lại. Song song, em sẽ thu thập file thật và
> câu hỏi thật để đánh giá sát thực tế hơn.

---

## 17. Kết luận (0:30)

**Slide:**
- Tiền xử lý cấu trúc + công cụ truy vấn: **99,2%** so với ~89% của cách chuyển máy móc
- Tiết kiệm token tới **18 lần** với file lớn
- Sản phẩm dùng được: VS Code Extension, xem trước, hỏi đáp có dẫn nguồn, theo dõi file
- Kiểm thử: lõi ~410 test, extension 41 test, webview 21 test, bộ đánh giá 37 test
- Mã nguồn mở (MIT)

**Lời nói:**
> Tóm lại, ExcelMind cho thấy muốn AI trả lời đúng về file Excel thì phải giúp AI hiểu đúng cấu trúc
> trước, và để phép tính cho máy tính làm. Kết quả: 99,2% câu trả lời đúng trên bộ test, tốn ít
> token hơn nhiều với file lớn, và đóng gói thành một extension dùng được ngay. Em xin cảm ơn thầy cô
> và các bạn đã lắng nghe, và rất mong nhận được câu hỏi và góp ý.

---

## Phụ lục: câu hỏi phản biện dự kiến

**Hỏi: 99,2% có cao bất thường không? Có phải bộ câu hỏi "dễ" cho hệ thống của em?**
> Đúng là có rủi ro này, và em đã nêu trong phần hạn chế. Câu hỏi được sinh bằng code, đúng các phép
> mà công cụ hỗ trợ. Tuy vậy, so sánh vẫn công bằng giữa các phương pháp: cùng câu hỏi, cùng model,
> cùng prompt. Và thí nghiệm đối chứng cho thấy cùng công cụ trên dữ liệu thô chỉ đạt 86,2%, nên con
> số cao không đến từ công cụ đơn thuần. Bước tiếp theo là đánh giá trên file thật.

**Hỏi: Sao không để AI viết code pandas hoặc SQL, linh hoạt hơn?**
> Chạy code do AI sinh trên máy người dùng là rủi ro an toàn, và khó kiểm soát lỗi. Truy vấn JSON giới
> hạn đủ cho các loại câu hỏi phổ biến (lọc, đếm, tổng, xếp hạng), dễ kiểm tra và hiển thị lại cho
> người dùng trong mục "Cách tính".

**Hỏi: Tập test đã bị "nhìn thấy" khi sửa, kết quả còn tin được không?**
> Em chỉnh tham số trên tập dev, nhưng hướng sửa có biết lỗi của lượt test trước, nên test không còn
> sạch hoàn toàn và em ghi rõ điều này. Kết quả trên dev (đã dùng để chỉnh) là 100%, trên test 99,2%;
> chênh lệch so với baseline lớn (27 câu chỉ phương pháp chính đúng, 2 câu ngược lại) nên khó giải
> thích bằng nhiễu.

**Hỏi: Gemini ở temperature 0 có cho kết quả ổn định không?**
> Không hoàn toàn: em chạy lặp và thấy dao động khoảng ±2–4 câu mỗi chế độ. Vì vậy chênh lệch dưới
> khoảng 2 điểm phần trăm (ví dụ giữa CSV thô, MarkItDown và ExcelMind không công cụ) được coi là
> nhiễu. Chênh lệch 10 điểm của phương pháp chính thì vượt xa mức đó.

**Hỏi: Dữ liệu có bị gửi ra ngoài không?**
> Chuyển đổi, xem trước và theo dõi file chạy hoàn toàn trên máy. Khi hỏi đáp, phần cấu trúc, vài
> dòng mẫu và kết quả truy vấn được gửi tới model đã chọn. Nếu dữ liệu nhạy cảm, có thể chọn model
> Ollama chạy trên máy, không gửi gì ra ngoài.

**Hỏi: Phát hiện bảng bằng `ndimage.label` có hạn chế gì?**
> Hai bảng đặt sát nhau không có dòng hoặc cột trống sẽ bị coi là một vùng; ngược lại một bảng bị dòng
> trống cắt rời sẽ thành hai mảnh (đã có bước nối mảnh dựa trên kiểu cột). Bảng xoay ngang chưa nhận
> được. Đây là hướng cải tiến tiếp.

**Hỏi: Vì sao chọn VS Code Extension thay vì add-in Excel hay web?**
> Giai đoạn 2 cần tích hợp vào ứng dụng quản lý file của nhóm khác, vốn là một VS Code extension, và
> chạy được cả trên web qua code-server. VS Code cũng có sẵn webview, quản lý bí mật (SecretStorage)
> và theo dõi file, giúp tập trung vào phần xử lý dữ liệu.

**Hỏi: Một câu hỏi mất bao lâu, tốn bao nhiêu?**
> Bản Gemini miễn phí mất khoảng 5–25 giây mỗi câu, chủ yếu do giới hạn 15 lượt/phút và cần 1–2 lượt
> truy vấn. Mỗi câu khoảng 5.000–6.000 token vào, gần như không đổi theo kích thước file.
