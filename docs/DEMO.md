# Kịch bản demo ExcelMind (5 phút)

Hai file lấy từ bộ dữ liệu đánh giá (`eval/dataset/files/`), đáp án đã kiểm tra bằng code:

| File | Vì sao chọn |
|---|---|
| `18_doanh_thu.xlsx` | Bảng không bắt đầu ở A1 (D4:N38), tiêu đề **3 tầng** có ô gộp (Doanh thu → Quý → Tháng), cột Khu vực gộp dọc, **4 dòng tổng** chen giữa ("Cộng khu vực …", "Tổng cộng") |
| `38_bang_luong.xlsx` | **File lớn**: 1.593 dòng × 11 cột, 9 dòng tổng theo phòng |

## Chuẩn bị (trước buổi demo 15 phút)

1. Chép hai file vào thư mục demo, ví dụ `D:\demo`. Không demo trực tiếp trong repo, để khỏi sửa bộ
   dữ liệu đánh giá. Giữ thêm một bản gốc ở `D:\demo\goc\` để khôi phục sau bước 4.
2. Mở VS Code ở `D:\demo`. Settings: `excelmind.model` = `gemini/gemini-3.5-flash-lite`,
   `excelmind.useTools` = bật.
3. Đặt API key **trước** bằng lệnh *ExcelMind: Đặt API key* (ô nhập ẩn ký tự). Trong lúc demo
   **không** mở `core/.env`, Settings JSON hay biến môi trường. Nhật ký Output không chứa key nên
   mở được.
4. Hỏi thử một câu để máy chủ nạp xong thư viện AI (câu đầu chậm thêm ~10 giây), rồi bấm *Xóa hội
   thoại*.
5. Mở sẵn `18_doanh_thu.xlsx` trong **Excel** ở cửa sổ bên cạnh.
6. Theme VS Code sáng (dễ nhìn trên máy chiếu), zoom 125%. Đóng các thông báo khác.

Thời gian trả lời đo được ở bản miễn phí: 5–25 giây mỗi câu (một hoặc hai lượt truy vấn). Trong lúc
chờ, giải thích các bước truy vấn đang hiện trên màn hình.

## Kịch bản

| Thời gian | Bước | Thao tác | Nói / kết quả mong đợi |
|---|---|---|---|
| 0:00–0:30 | 1. Vấn đề | Chỉ vào file `18_doanh_thu.xlsx` trong Excel | "File báo cáo thật thường có tiêu đề nhiều tầng, ô gộp, dòng cộng chen giữa. Chuyển máy móc sang CSV thì AI không biết 'Tháng 1' thuộc 'Quý 1' và dễ cộng cả dòng 'Cộng khu vực'." |
| 0:30–1:15 | 2. Xem trước | VS Code: chuột phải `18_doanh_thu.xlsx` → *Xem trước* | Trái: lưới ô gốc, vùng bảng D4:N38 tô màu, dòng tiêu đề báo cáo là vùng mô tả. Phải: Markdown, cột phẳng "Doanh thu 6 tháng đầu năm 2025 (triệu đồng) - Quý 1 - Tháng 1", dòng "Dữ liệu: (32 dòng, dòng 17, 25, 37, 38 là dòng tổng)", cột "Dòng" giữ số dòng Excel |
| 1:15–2:30 | 3. Hỏi đáp | Mở khung *Hỏi đáp* (biểu tượng ExcelMind), file đang chọn là `18_doanh_thu.xlsx`. Hỏi: **"Tổng doanh thu tháng 1 của khu vực Miền Bắc là bao nhiêu?"** | Hiện bước truy vấn (lọc Khu vực = Miền Bắc, tổng cột Tháng 1). Trả lời **5.737 triệu đồng**. Mở **Cách tính**: truy vấn đã chạy và các dòng nguồn 7–16. Bấm liên kết **(Sheet Doanh thu, dòng …)**: panel xem trước cuộn tới và tô sáng đúng dòng. Nhấn mạnh: dòng 17 "Cộng khu vực Miền Bắc" không bị cộng trùng |
| | | Hỏi tiếp: **"Còn Miền Nam thì sao?"** | AI hiểu câu nối tiếp, truy vấn lại: **4.955 triệu đồng** |
| 2:30–3:30 | 4. File lớn | Chọn `38_bang_luong.xlsx` trong dropdown file của khung chat. Hỏi: **"Có bao nhiêu nhân viên thuộc phòng Kế toán có số ngày công dưới 23,5?"** | Trả lời **76**. Chỉ vào dòng số liệu: khoảng **6.000 token** vào. Nói: "Gửi nguyên file thì khoảng 133.000 token; trong đánh giá, CSV thô trả lời 61 và MarkItDown trả lời 53, đều sai." |
| | | (Nếu còn thời gian) **"Kể tên các nhân viên thuộc phòng Marketing có lương thực lĩnh nhỏ hơn 7.860.000 đồng."** | **Phan Thị Tâm, Hoàng Mạnh Mai, Võ Thùy Hà, Bùi Minh Hòa**. Hai phương pháp đối chứng trả lời "không đủ dữ liệu" |
| 3:30–4:20 | 5. Theo dõi file | Chuột phải `18_doanh_thu.xlsx` → *Bật/tắt theo dõi file này*. Sang Excel, sửa ô **H7** (Cầu Giấy, tháng 1) từ `341` thành `1341`, **Ctrl+S** | Khoảng 2 giây sau có thông báo "Đã cập nhật 18_doanh_thu.xlsx: Sheet Doanh thu, … ô đổi giá trị"; Markdown preview và lưới tự làm mới. Trong khung chat chọn lại `18_doanh_thu.xlsx`, hỏi lại câu ở bước 3: **6.737 triệu đồng** |
| 4:20–5:00 | 6. Kết quả | Mở README, mục *Kết quả đánh giá* | 240 câu test: ExcelMind + truy vấn **99,2%**, CSV thô 88,8%, MarkItDown 89,6%, cùng công cụ trên dữ liệu thô 86,2%. Nói rõ giới hạn: dữ liệu tổng hợp, một model, file nhỏ tốn token hơn gửi nguyên file |

Sau demo: chép lại `D:\demo\goc\18_doanh_thu.xlsx` để khôi phục ô H7, rồi tắt theo dõi.

## Câu hỏi dự phòng (đã có đáp án)

| File | Câu hỏi | Đáp án |
|---|---|---|
| 18_doanh_thu | Trong khu vực Miền Bắc, chi nhánh nào có doanh thu tháng 3 thấp nhất? | Chi nhánh Long Biên |
| 18_doanh_thu | Kể tên 5 chi nhánh có doanh thu tháng 3 lớn nhất. | Hội An, Thanh Hóa, Huế, Đống Đa, Bắc Ninh (MarkItDown sai một tên) |
| 18_doanh_thu | Số chi nhánh thuộc khu vực Miền Nam có loại hình là Đại lý là bao nhiêu? | 1 |
| 38_bang_luong | Bình quân mỗi nhân viên có số ngày công là bao nhiêu? | 23,44 (CSV thô 22,6; MarkItDown 22,26) |
| 38_bang_luong | Nhân viên Phạm Thanh Định thuộc chức vụ nào? | Nhân viên |

Đáp án tính trên file gốc, trước khi sửa ô H7 ở bước 5.

## Phương án dự phòng

| Sự cố | Cách xử lý |
|---|---|
| Mất mạng | Bước 1, 2, 5 (chuyển đổi, xem trước, theo dõi) chạy hoàn toàn trên máy, vẫn demo được. Thay bước 3–4 bằng video quay sẵn hoặc ảnh chụp câu trả lời. Nếu máy có Ollama: đổi `excelmind.model` = `ollama/qwen3` (đã `ollama pull` trước; chậm hơn và có thể kém chính xác hơn Gemini) |
| Hết hạn mức (429) hoặc quá tải (503) | Chờ 1 phút hỏi lại. Chuẩn bị sẵn key thứ hai ở **project Google Cloud khác** (hạn mức tính theo project) và đổi bằng *Đặt API key*, không dán key lên màn hình chung |
| Câu trả lời chậm quá 30 giây | Bấm **Dừng** (minh họa luôn chức năng hủy) rồi chuyển sang câu dự phòng ngắn hơn |
| AI trả lời sai hoặc khác đáp án | Mở *Cách tính* để xem truy vấn; nói thật đây là 2/240 trường hợp đo được; chuyển sang câu tiếp |
| Máy chủ lỗi | *ExcelMind: Khởi động lại máy chủ*; xem *Mở nhật ký* |
| Không mở được Excel | Bỏ bước 5, chỉ nói qua bằng ảnh chụp thông báo và nhật ký `18_doanh_thu.changelog.md` đã làm trước (không sửa file bằng openpyxl: file lưu ra mất giá trị công thức lưu sẵn) |

Bảng kết quả đánh giá chạy hoàn toàn từ cache, không cần mạng:
`uv run --group eval python ../eval/run_eval.py --model gemini/gemini-3.5-flash-lite --split all --offline`
(trong `core/`).
