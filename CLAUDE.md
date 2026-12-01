# ExcelMind — hướng dẫn cho Claude Code

## Bắt đầu mỗi phiên
1. Đọc docs/PROJECT.md (dự án, kiến trúc, quy ước) và docs/PROGRESS.md (đã làm gì, còn gì).
   Khi làm phần extension, đọc thêm docs/RPC.md.
2. Chỉ làm đúng phân đoạn được giao. Cần sửa code của phân đoạn khác thì báo trước.
3. Trước khi code, tóm tắt kế hoạch tối đa 10 dòng và chờ xác nhận.

## Môi trường
- Windows + PowerShell. Đường dẫn có dấu cách: luôn đặt trong ngoặc kép.
- Python: chạy trong core/ bằng uv run. Không dùng pip, không dùng Python hệ thống.
- Node: chạy trong extension/ (hoặc extension/webview/) bằng npm.

## Thư viện
- Cần thư viện mới thì tự cài bằng lệnh: uv add <gói> (hoặc uv add --dev / --group eval)
  trong core/; npm install <gói> (hoặc -D) trong extension/.
- Không sửa tay phần dependencies của pyproject.toml hoặc package.json.
- Ghi thư viện mới và lý do vào mục Công nghệ của docs/PROJECT.md.

## Kiểm tra trước khi báo xong
- uv run pytest và uv run ruff check . (trong core/) phải qua.
- Có extension: npm run build và npm test (trong extension/) phải qua.
- Không sửa hoặc xóa test cũ chỉ để cho qua. Test hỏng thì giải thích nguyên nhân và hỏi.

## Quy tắc khác
- Không tự commit hay push; người dùng tự commit sau khi kiểm tra.
- Không đưa API key vào code, log hay file được commit.
- Thay đổi kiến trúc hoặc cấu trúc thư mục thì cập nhật docs/PROJECT.md.
- Khi được yêu cầu kết thúc phân đoạn: cập nhật docs/PROGRESS.md (tick phân đoạn,
  quyết định kỹ thuật, lỗi còn tồn, ghi chú cho phiên sau, một dòng nhật ký).
- Trả lời người dùng bằng tiếng Việt. Yêu cầu chưa rõ thì hỏi lại, không tự đoán.
- Gặp vấn đề (lỗi, nhiều cách làm, thiết kế chưa rõ): đưa ra MỘT khuyến nghị cụ thể kèm lý do
  ngắn và rủi ro nếu có, KHÔNG liệt kê các lựa chọn để người dùng tự chọn. Phương án khác
  chỉ nhắc trong một câu khi thật sự đáng cân nhắc. Việc khó hoàn tác (xóa file, đổi kiến
  trúc, đổi định dạng dữ liệu) vẫn phải chờ người dùng đồng ý trước khi làm.

## Lệnh hay dùng
- cd core; uv sync; uv run pytest; uv run ruff check .
- uv run python tests/fixtures/generate_fixtures.py
- uv run excel2md convert <file|thư mục>   (từ P5)
- uv run excel2md ask <file> "<câu hỏi>"   (từ P6)
- cd extension; npm run build; npm test   (từ P9)
