# Cài ExcelMind trên máy Windows mới

ExcelMind có hai phần, cần cài cả hai:

| Phần | File | Cài bằng |
|---|---|---|
| Lõi Python `excel2md` (đọc Excel, xử lý, hỏi đáp AI) | `excel2md-0.1.0-py3-none-any.whl` | `uv tool install` |
| VS Code Extension (giao diện) | `excelmind-0.1.0.vsix` | VS Code |

Máy **không cần** Python, Node.js hay mã nguồn dự án; uv tự tải Python 3.12. Thời gian cài khoảng 5
phút, cần mạng.

Hai file trên lấy từ người phát triển, hoặc tự build theo mục [Tự build từ mã nguồn](#tự-build-từ-mã-nguồn).
Ví dụ dưới đây giả sử cả hai file nằm trong `C:\Users\<bạn>\Downloads`.

## Bước 1. Cài uv

Mở **PowerShell** (không cần quyền admin):

```powershell
irm https://astral.sh/uv/install.ps1 | iex
```

**Đóng PowerShell, mở lại**, rồi kiểm tra bằng `uv --version`. Lệnh phải in ra phiên bản, ví dụ `uv 0.11.3`.

## Bước 2. Cài lõi excel2md

```powershell
uv tool install "$env:USERPROFILE\Downloads\excel2md-0.1.0-py3-none-any.whl"
uv tool update-shell
```

- Lần đầu uv tải Python 3.12 và các thư viện (pandas, LiteLLM…), mất 1–3 phút.
- `uv tool update-shell` thêm `%USERPROFILE%\.local\bin` vào PATH. **Đóng PowerShell, mở lại**, rồi
  kiểm tra:

```powershell
excel2md --help
```

Lệnh phải in danh sách lệnh `convert`, `ask`, `serve`. Nếu báo "not recognized", xem mục
[Lỗi thường gặp](#lỗi-thường-gặp).

## Bước 3. Cài VS Code và extension

1. Cài VS Code bản **1.105 trở lên** (https://code.visualstudio.com/), hoặc
   `winget install Microsoft.VisualStudioCode`.
2. Cài file `.vsix` bằng một trong hai cách:
   - VS Code → Extensions (Ctrl+Shift+X) → nút `…` ở góc trên → **Install from VSIX…** → chọn
     `excelmind-0.1.0.vsix`;
   - hoặc chạy trong PowerShell:
     `code --install-extension "$env:USERPROFILE\Downloads\excelmind-0.1.0.vsix"`.
3. **Đóng hết cửa sổ VS Code rồi mở lại**, để VS Code nhận PATH mới có lệnh `excel2md`.

## Bước 4. Đặt API key

ExcelMind mặc định dùng model `gemini/gemini-3.5-flash-lite` của Google (có hạn mức miễn phí).

1. Lấy key tại https://aistudio.google.com/apikey (đăng nhập Google → *Create API key*). Nếu hạn mức
   bị chia sẻ với project khác, chọn *in new project*.
2. Trong VS Code: **Ctrl+Shift+P** → gõ `ExcelMind: Đặt API key` → dán key → Enter.

Key được lưu trong SecretStorage của VS Code (kho mật khẩu của Windows), không ghi ra file nào. Đặt
lại key thì chạy lại lệnh đó.

> Không muốn gửi dữ liệu lên Google? Cài [Ollama](https://ollama.com), chạy `ollama pull qwen3`, rồi
> đặt `excelmind.model` = `ollama/qwen3` trong Settings. Không cần API key.

## Bước 5. Dùng thử

1. File → Open Folder… → chọn thư mục có file Excel.
2. Chuột phải một file `.xlsx` → **Chuyển sang Markdown**. File `.md` hiện ra cạnh file gốc.
3. Bấm biểu tượng **ExcelMind** trên thanh bên trái → khung **Hỏi đáp** → gõ câu hỏi, ví dụ "Tổng
   doanh thu tháng 1 là bao nhiêu?".

Lần chạy đầu, Output "ExcelMind" (lệnh `ExcelMind: Mở nhật ký`) phải có hai dòng:

```
Khởi động máy chủ: C:\Users\<bạn>\.local\bin\excel2md.exe serve (thư mục …)
Máy chủ sẵn sàng: excel2md 0.1.0, PID …
```

## Cập nhật và gỡ cài đặt

- Cập nhật lõi: `uv tool install --force <file .whl mới>`. Cập nhật extension: cài file `.vsix` mới
  như Bước 3. Nên cập nhật cả hai cùng lúc, vì extension cảnh báo khi phiên bản lõi khác phiên bản nó cần.
- Gỡ cài đặt: `uv tool uninstall excel2md` và gỡ extension trong VS Code. Muốn xóa key cũ thì chạy
  `ExcelMind: Đặt API key` với ô trống trước khi gỡ.

## Lỗi thường gặp

| Hiện tượng | Nguyên nhân | Cách xử lý |
|---|---|---|
| `excel2md` hoặc `uv` "is not recognized" | PowerShell chưa nhận PATH mới | Đóng và mở lại PowerShell; vẫn lỗi thì chạy `uv tool update-shell` rồi mở lại |
| VS Code báo "Không tìm thấy Python để chạy lõi ExcelMind" | VS Code mở trước khi cài lõi nên chưa có PATH mới | Đóng **hết** cửa sổ VS Code rồi mở lại. Vẫn lỗi: Settings → `excelmind.pythonPath` = `%APPDATA%\uv\tools\excel2md\Scripts\python.exe` (thay `%APPDATA%` bằng đường dẫn thật, ví dụ `C:\Users\<bạn>\AppData\Roaming`) |
| "Không khởi động được lõi ExcelMind" | Lõi cài lỗi, hoặc phần mềm diệt virus chặn `excel2md.exe` | `ExcelMind: Mở nhật ký` để xem dòng `[python]`; cài lại bằng `uv tool install --force …`; cho phép `excel2md.exe` trong phần mềm diệt virus |
| Cảnh báo "Phiên bản lõi excel2md (…) khác phiên bản extension cần" | Lõi và extension khác phiên bản | Cài lại wheel cùng phiên bản với `.vsix` (`--force`) |
| Khung chat hiện "Đặt API key" hoặc lỗi API key | Chưa đặt key, hoặc key sai hay đã bị thu hồi | Làm lại Bước 4. Key Gemini phải bắt đầu bằng `AIza` |
| "Chưa chọn model AI" | `excelmind.model` bị xóa trống và không có `.env` | Settings → `excelmind.model` = `gemini/gemini-3.5-flash-lite` |
| Đặt model mà không hiện nút "Đặt API key" | Tên model thiếu tiền tố nhà cung cấp (`gemini-3.5-flash-lite`), LiteLLM hiểu là Vertex AI | Luôn ghi đủ dạng `gemini/<model>`, `ollama/<model>` |
| Lỗi hết hạn mức / quá tải (429, 503) | Bản miễn phí giới hạn số lượt mỗi phút và mỗi ngày | Chờ 1 phút rồi hỏi lại; hết hạn mức ngày thì tạo key ở project mới hoặc dùng Ollama |
| Lỗi kết nối, hết thời gian chờ | Mất mạng, mạng công ty chặn, cần proxy | Kiểm tra mạng; mạng có proxy thì đặt biến môi trường `HTTPS_PROXY` rồi mở lại VS Code |
| "Đã có file '….md' không phải do ExcelMind tạo nên không ghi đè" | Cạnh file Excel đã có file `.md` cùng tên của bạn | Đổi tên file đó, hoặc đặt `excelmind.outputDir` sang thư mục khác |
| "File đang bị khóa" khi theo dõi | Excel đang ghi file | ExcelMind tự thử lại sau 1, 2, 4 giây; lỗi kéo dài thì lưu lại trong Excel |
| Theo dõi file không phản ứng | File nằm trên ổ mạng, OneDrive "chỉ online" hoặc WSL | Chép file về ổ máy; hoặc bấm *Chuyển sang Markdown* bằng tay |
| Câu trả lời đầu tiên chậm ~10 giây | Lõi đang nạp thư viện AI lần đầu | Bình thường; các câu sau nhanh hơn |

Khi báo lỗi cho người phát triển, gửi nội dung Output "ExcelMind" (lệnh `ExcelMind: Mở nhật ký`).
Nhật ký không chứa API key.

## Tự build từ mã nguồn

Cần uv và Node.js LTS (xem README gốc).

```powershell
cd "<repo>\core"
uv build                         # -> core\dist\excel2md-0.1.0-py3-none-any.whl
cd "<repo>\extension"
npm install; npm --prefix webview install
npm run package                  # vsce package --no-dependencies -> excelmind-0.1.0.vsix
npx vsce ls --no-dependencies    # kiểm tra danh sách file trong gói
```
