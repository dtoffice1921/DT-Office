# Tauri cho Mac: giai đoạn 4 (Sheets, Slides, PDF và MCP cho Claude)

Giai đoạn 4 đưa Excel, PowerPoint và PDF vào bản DT Office Lite, và kèm Node
để Claude Desktop, Claude Code dùng được máy chủ MCP của DT Office. Bản
Electron không bị thay đổi. Hướng dẫn kỹ thuật ở
[apps/tauri/README.md](../../apps/tauri/README.md).

Hướng đã chọn (12/12): kèm Node trong bản Lite, ưu tiên MCP cho Claude, và
dùng lại nguyên mã Node của Sheets, Slides, PDF thay vì viết lại.

## Đã làm

- **Node và bộ lệnh genoffice.** Bản Lite mang theo Node 22 (bản chính thức,
  kiểm SHA-256) và bộ lệnh `genoffice` trong `Contents/Resources/cli`. Bộ lệnh
  chạy được mà máy không cần cài Node.
- **MCP cho Claude.** Menu **DT Office → Kết nối MCP với Claude…** ghi cấu hình
  cho Claude Desktop và đăng ký với Claude Code (nếu máy có lệnh `claude`).
  Khởi động lại Claude Desktop là thấy 32 công cụ của DT Office. Không cần
  khóa API hay tài khoản nào ngoài tài khoản Claude của thầy.
- **Excel, PowerPoint, PDF.** Mở `.xlsx`, `.xls`, `.csv`, `.pptx` và `.pdf`
  bằng chính giao diện của Sheets, Slides, PDF. Màn hình chào và menu Tệp có
  thêm Bảng tính mới và Bản trình chiếu mới.
- **Chạy lại mã Node có sẵn.** Phần xử lý tệp của ba ứng dụng (khoảng 33.000
  dòng) chạy nguyên trong Node đi kèm (`sidecar/office-sidecar.cjs`). Bản Lite
  chuyển lời gọi qua lại, và tự lo hộp thoại mở/lưu, hỏi lưu khi đóng, in, đổi
  tiêu đề cửa sổ.
- **Lưu và hỏi lưu.** Cmd+S lưu được Excel và PowerPoint. Đóng tài liệu có
  thay đổi thì hỏi Lưu / Không lưu / Hủy bằng tiếng Việt. Bản khôi phục của
  Sheets hiện lại khi mở tệp sau lần tắt ngang.

## Chưa làm

- Nút AI trong Sheets, Slides, PDF (Gemini AI, Làm đẹp bằng AI…) vẫn hiện
  nhưng chưa chạy, giống phần Docs.
- Công cụ MCP cần đọc tài liệu đang mở trong ứng dụng (vùng chọn, danh sách
  tài liệu đang mở) chỉ chạy với bản Electron. Công cụ tạo, đọc, sửa, chuyển
  đổi tệp trên đĩa chạy được.
- Chưa thử trên máy thật: lưu PDF đã sửa, in, Lưu thành, chèn video trong
  Slides.
- Ứng dụng chưa ký (như các giai đoạn trước), nên lần đầu phải mở bằng chuột
  phải → Mở.

## Kiểm tra tự động

| Hạng mục                                        | Kết quả                                               |
| ----------------------------------------------- | ----------------------------------------------------- |
| `genoffice mcp`: bắt tay và liệt kê công cụ     | 32 công cụ                                            |
| `genoffice create` tạo `.docx` bằng Node đi kèm | Tạo được tệp                                          |
| Phần Node của Sheets, Slides, PDF khởi động     | Trả lời sẵn sàng                                      |
| Mở tệp mẫu (Linux, Xvfb)                        | PDF, Excel có công thức, PowerPoint 5 trang hiện đúng |
| Sửa ô Excel rồi Cmd+S                           | Tệp trên đĩa có giá trị mới                           |
| Sửa ghi chú PowerPoint rồi Cmd+S                | Tệp trên đĩa có ghi chú mới                           |
| Đóng Excel chưa lưu → Lưu                       | Hỏi bằng tiếng Việt, tệp được lưu                     |
| Rust, TypeScript                                | Biên dịch sạch, các bài thử đều qua                   |
