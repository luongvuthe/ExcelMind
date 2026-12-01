---
source: totals.xlsx
updated: '2026-12-01T20:42:49+07:00'
sheets:
- Lương tháng 11
warnings:
- 'Sheet ''Lương tháng 11'': 7 ô công thức chưa có giá trị tính sẵn (E2, E3, E4, E5, C6, ...). File có thể chưa từng được lưu bằng Excel; mở và lưu lại bằng Excel để có kết quả.'
---

# Sheet: Lương tháng 11

## Bảng 1 (vùng A1:E6)

Cấu trúc:

| Cột | Kiểu | Ghi chú |
|---|---|---|
| STT | integer |  |
| Họ và tên | text |  |
| Lương cơ bản | integer |  |
| Phụ cấp | integer |  |
| Thực lĩnh | integer | công thức: =C{r}+D{r}; 4 ô công thức chưa có kết quả tính sẵn |

Dữ liệu: (5 dòng, dòng 6 là dòng tổng)

| Dòng | STT | Họ và tên | Lương cơ bản | Phụ cấp | Thực lĩnh |
|---|---|---|---|---|---|
| 2 | 1 | Nguyễn Thị Lan | 12500000 | 1500000 | =C2+D2 |
| 3 | 2 | Trần Văn Minh | 15000000 | 2000000 | =C3+D3 |
| 4 | 3 | Lê Thị Ngọc | 11000000 | 1200000 | =C4+D4 |
| 5 | 4 | Phạm Văn Ôn | 16500000 | 2500000 | =C5+D5 |
| 6 (tổng) | Tổng cộng |  | =SUM(C2:C5) | =SUM(D2:D5) | =SUM(E2:E5) |
