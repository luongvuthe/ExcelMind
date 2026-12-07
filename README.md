# ExcelMind

Trợ lý AI giúp đọc hiểu chính xác file Excel. ExcelMind tiền xử lý file `.xlsx` / `.xls` / `.csv`
(phát hiện vùng bảng, xử lý ô gộp, làm phẳng tiêu đề nhiều tầng, chuẩn hóa số và ngày kiểu Việt Nam,
đánh dấu dòng tổng), sau đó xuất Markdown kèm schema để AI trả lời câu hỏi đúng và dẫn nguồn
(Sheet X, dòng Y). Sản phẩm là một VS Code Extension, chạy trên lõi Python.

> Trạng thái: đang phát triển (giai đoạn 1). Xem tiến độ trong [docs/PROGRESS.md](docs/PROGRESS.md),
> còn kiến trúc và quy ước ở [docs/PROJECT.md](docs/PROJECT.md).

## Cấu trúc

- `core/`: lõi Python (gói `excel2md`), gồm đọc file, tiền xử lý, xuất Markdown và hỏi đáp AI.
- `extension/`: VS Code Extension (TypeScript).
- `eval/`: bộ dữ liệu và công cụ đánh giá thực nghiệm.
- `docs/`: tài liệu dự án.

## Cài môi trường trên Windows

Cần [uv](https://docs.astral.sh/uv/) (quản lý Python) và Node.js LTS. Mở PowerShell:

```powershell
# 1. Cài uv (nếu chưa có), sau đó mở lại terminal
irm https://astral.sh/uv/install.ps1 | iex

# 2. Cài Python 3.12 cho dự án (không dùng Python của máy)
uv python install 3.12

# 3. Cài Node.js LTS (cho phần extension)
winget install OpenJS.NodeJS.LTS

# 4. Cài thư viện cho lõi Python
cd "<đường dẫn tới>\ExcelMind\core"
uv sync

# 5. Sinh file mẫu và chạy kiểm tra
uv run python tests/fixtures/generate_fixtures.py
uv run pytest
uv run ruff check .
```

Nếu đường dẫn có dấu cách, luôn đặt nó trong ngoặc kép.

## Cấu hình AI

Sao chép `core/.env.example` thành `core/.env`, rồi điền tên mô hình và API key:

```
EXCEL2MD_MODEL=gemini/gemini-3.5-flash-lite
GEMINI_API_KEY=...
```

File `.env` đã nằm trong `.gitignore`, vì vậy không bao giờ commit API key.
