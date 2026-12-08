# Kiểm tra tay ExcelMind trong VS Code thật (P9–P11b)

Mục đích: kiểm tra những thứ test tự động không thấy được, như giao diện, màu, thao tác chuột,
model thật và tải lại cửa sổ. Ghi kết quả vào cột **KQ**: `Đạt`, `Lỗi: <mô tả ngắn>` hoặc
`Bỏ qua`. Lỗi nào cũng nên kèm ảnh chụp và vài dòng cuối của Output "ExcelMind".

## Chuẩn bị

1. Mở **thư mục gốc repo** trong VS Code. Nếu terminal không nhận `node`, chạy
   `$env:Path = "C:\Program Files\nodejs;" + $env:Path`.
2. `cd extension; npm run build`; `cd core; uv sync`.
3. Mở Settings của cửa sổ thử nghiệm (sau khi bấm F5) và đặt `excelmind.outputDir` thành một thư mục
   ngoài repo, ví dụ `D:\excelmind-out`. Như vậy file `.md` không ghi vào `core/tests/fixtures`.
4. Chép vào một thư mục thử, ví dụ `D:\excelmind-test`:
   - `core/tests/fixtures/` (cả thư mục);
   - `eval/dataset/files/18_doanh_thu.xlsx` và `38_bang_luong.xlsx`.
5. Bấm **F5** và chọn "Chạy extension ExcelMind". Trong cửa sổ thử nghiệm, File → Open Folder →
   `D:\excelmind-test`.
6. Cần API key Gemini cho phần D. Mục D2–D3 đặt key qua
   lệnh của extension.

## A. Khởi động, chuyển đổi (P9)

| # | Thao tác | Kết quả mong đợi | KQ |
|---|---|---|---|
| A1 | Mở cửa sổ thử nghiệm, nhìn thanh trạng thái | Có mục ExcelMind; máy chủ chưa chạy cho tới khi dùng lần đầu | |
| A2 | Chuột phải `totals.xlsx` trong Explorer | Menu có: Xem trước, Chuyển sang Markdown, Bật/tắt theo dõi file này | |
| A3 | Chọn *Chuyển sang Markdown* | Có thanh tiến trình; `totals.md` xuất hiện trong `outputDir` và mở preview bên cạnh; Output có cảnh báo "công thức chưa có kết quả" | |
| A4 | Chọn cùng lúc 3 file (Ctrl+click) rồi *Chuyển sang Markdown* | Tạo đủ 3 file `.md`, không mở preview | |
| A5 | Chuột phải trên **tab** đang mở của một file `.xlsx` | Có 3 lệnh như A2 | |
| A6 | Tạo `D:\excelmind-test\simple.md` với nội dung "ghi chú của tôi", để `outputDir` trống, chuyển `simple.xlsx` | Báo lỗi "không phải do ExcelMind tạo nên không ghi đè"; `simple.md` giữ nguyên nội dung | |
| A7 | Command Palette: *ExcelMind: Khởi động lại máy chủ*, rồi *Mở nhật ký* | Output ghi dừng/khởi động, có dòng "Máy chủ sẵn sàng: excel2md 0.1.0" | |
| A8 | Đặt `excelmind.pythonPath` = `C:\khong\co\python.exe`, chuyển một file | Thông báo lỗi có nút "Mở nhật ký"/"Mở cài đặt", gợi ý `uv tool install`; xóa cài đặt thì chạy lại được | |
| A9 | Mở file `hong.xlsx` (đổi tên một file `.txt` thành `.xlsx`) rồi chuyển đổi | Thông báo lỗi tiếng Việt, không có traceback | |

## B. Theo dõi file (P10)

| # | Thao tác | Kết quả mong đợi | KQ |
|---|---|---|---|
| B1 | Chuột phải `18_doanh_thu.xlsx` → *Bật/tắt theo dõi file này* | Thanh trạng thái hiện `$(eye) 1 · <giờ>`; có `.md` và `.changelog.md` | |
| B2 | Mở file bằng **Excel**, sửa một ô doanh thu, **Ctrl+S** | Khoảng 2 giây sau có thông báo "Đã cập nhật 18_doanh_thu.xlsx: Sheet Doanh thu, … ô đổi giá trị" và nút mở nhật ký; Markdown preview cập nhật | |
| B3 | Thêm 2 dòng dữ liệu trong Excel và lưu | Thông báo "thêm 2 dòng"; nhật ký có mục mới ở trên cùng | |
| B4 | Lưu liên tục 3 lần trong 1 giây | Chỉ một lần đồng bộ (debounce), không báo lỗi khóa file | |
| B5 | Tắt VS Code, sửa file trong Excel, mở lại VS Code | File tự đồng bộ lại, có thông báo thay đổi | |
| B6 | Đóng VS Code, xóa một file đang theo dõi, mở lại | Số file trên thanh trạng thái giảm; Output ghi "đã bị xóa, bỏ theo dõi" | |
| B7 | Mở thư mục `.excel2md/` trong `outputDir` | Có `.gitignore` chứa `*` cạnh file `*.cache.json` | |
| B8 | Chuột phải → *Bật/tắt theo dõi* lần nữa | Thanh trạng thái về 0, sửa file không còn thông báo | |

## C. Xem trước (P11a)

| # | Thao tác | Kết quả mong đợi | KQ |
|---|---|---|---|
| C1 | Chuột phải `18_doanh_thu.xlsx` → *Xem trước* | Cột trái: lưới ô gốc, ô gộp tiêu đề 3 tầng đúng (Quý 1 trải 3 cột tháng), vùng bảng và vùng mô tả tô màu khác nhau; cột phải: Markdown preview | |
| C2 | Đổi sheet bằng dropdown (dùng `multi_sheet.xlsx`) | Lưới đổi sheet, sheet ẩn có ghi chú | |
| C3 | Xem trước `38_bang_luong.xlsx` (1.593 dòng) | Có câu báo lưới bị cắt; nút *Đoạn sau* tải dòng 501–1000; cuộn mượt | |
| C4 | Bấm *Làm mới* sau khi sửa file (không theo dõi) | Lưới cập nhật | |
| C5 | Rê chuột lên ô dài | Tooltip hiện địa chỉ, toàn văn, công thức (nếu có) | |

## D. Khung chat với model thật (P11b)

| # | Thao tác | Kết quả mong đợi | KQ |
|---|---|---|---|
| D1 | Bấm biểu tượng ExcelMind trên Activity Bar | Mở view "Hỏi đáp"; icon nhìn rõ | |
| D2 | Tạm đổi tên `core/.env` thành `core/.env.bak` (máy chủ chạy với cwd = `core/` nên vẫn đọc `.env`), *Khởi động lại máy chủ*, mở khung chat | Có dải "Đặt API key"; bấm vào thì hỏi key (ô nhập ẩn ký tự). Xong mục D thì đổi tên lại | |
| D3 | Nhập key; mở Output | Dải biến mất; Output chỉ ghi tên nhà cung cấp, KHÔNG có key | |
| D4 | Mở tab `18_doanh_thu.xlsx`, hỏi "Tổng doanh thu tháng 1 của khu vực Miền Bắc là bao nhiêu?" | Hiện bước "Truy vấn…" đang chạy; trả lời **5.737 triệu đồng**; có "Cách tính" (lọc Khu vực = Miền Bắc, tổng cột Tháng 1); số token, số lượt truy vấn, thời gian | |
| D5 | Bấm liên kết nguồn "(Sheet Doanh thu, dòng …)" | Panel xem trước mở đúng sheet, cuộn tới và tô sáng đúng dòng | |
| D6 | Hỏi tiếp "Còn Miền Nam thì sao?" | AI hiểu câu nối tiếp (history), truy vấn lại, ra **4.955 triệu đồng** | |
| D7 | Đổi sang `38_bang_luong.xlsx`, hỏi "Có bao nhiêu nhân viên thuộc phòng Kế toán có số ngày công dưới 23,5?" | Trả lời **76** | |
| D8 | Đặt câu hỏi rồi bấm **Dừng** ngay | Lượt hiện "Đã dừng"; hỏi câu mới được ngay | |
| D9 | Đang trả lời thì ẩn view (bấm Explorer), lát sau mở lại | Câu trả lời vẫn hiện đủ | |
| D10 | Developer: Reload Window | Hội thoại hiện lại; lượt đang chạy (nếu có) ghi "Bị gián đoạn" | |
| D11 | *Xóa hội thoại*, rồi Reload Window | Hội thoại trống | |
| D12 | Đặt key sai (lệnh *Đặt API key*, nhập "abc"), hỏi một câu | Thông báo lỗi API key tiếng Việt kèm nút Đặt API key. Xong thì đặt lại key đúng | |
| D13 | Ngắt mạng (tắt Wi-Fi), hỏi một câu | Lỗi kết nối tiếng Việt, không treo; bật lại mạng thì hỏi được | |
| D14 | Settings: tắt `excelmind.useTools`, hỏi một câu | Câu trả lời hiện dần từng phần (streaming) | |
| D15 | Hỏi câu không có trong dữ liệu ("Giám đốc chi nhánh Huế tên gì?") | AI nói không đủ dữ liệu, không bịa | |

## E. Theme và hiển thị

| # | Thao tác | Kết quả mong đợi | KQ |
|---|---|---|---|
| E1 | Theme **Light** (Ctrl+K Ctrl+T → Light Modern): xem lưới + chat | Chữ, viền, màu tô vùng đọc rõ; nút đúng phong cách VS Code | |
| E2 | Theme **Dark Modern** | Như E1 | |
| E3 | Theme **High Contrast** (sáng và tối) | Liên kết nguồn, ô tô sáng vẫn phân biệt được | |
| E4 | Đổi theme khi panel và chat đang mở | Màu đổi ngay, không cần mở lại | |
| E5 | Zoom (Ctrl + / Ctrl -) | Bố cục không vỡ | |

## F. Bản cài đặt (.vsix + wheel), nếu có máy thứ hai

Làm theo [INSTALL.md](INSTALL.md) trên máy chưa có repo, rồi lặp lại A3, D4 và D5.

| # | Thao tác | Kết quả mong đợi | KQ |
|---|---|---|---|
| F1 | Cài xong, mở thư mục có file Excel, chuyển đổi | Output: "Khởi động máy chủ: …\excel2md.exe serve", "Máy chủ sẵn sàng: excel2md 0.1.0" | |
| F2 | Hỏi trong chat (model mặc định) | Trả lời bình thường mà không cần `.env` | |

## Báo lỗi

Gửi lại bảng đã điền. Với mỗi dòng Lỗi: các bước làm, ảnh chụp, đoạn Output "ExcelMind" (xóa
API key nếu lỡ dán).
