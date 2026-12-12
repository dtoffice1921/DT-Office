# Tauri cho Mac: giai đoạn 5 (MCP sửa tài liệu đang mở, nút AI, tên DT Office)

Giai đoạn 5 làm ba việc thầy đồng ý ngày 12/12. Bản Electron giữ nguyên, trừ
tên hiển thị trong Claude Desktop (việc 3).

## Đã làm

- **MCP sửa tài liệu đang mở.** Khi bản Lite đang chạy, Claude dùng được các
  công cụ làm việc trực tiếp trên cửa sổ đang mở, như bản Electron: liệt kê
  tài liệu đang mở, đọc, chèn và sửa nội dung Word, đặt ô Excel, đọc và sửa
  PowerPoint, lưu, đóng, và tạo tài liệu mới hiện ngay trong ứng dụng. Phần
  Node đi kèm mở một cổng riêng (`live-mcp.sock` trong thư mục dữ liệu của ứng
  dụng, chỉ tài khoản của thầy đọc được), và lệnh `genoffice mcp` của bản Lite
  tự nối vào đó.
- **Nút AI.** Khung AI và các nút AI trong Word, Excel, PowerPoint, PDF,
  Markdown, HTML chạy bằng đúng mã AI của bản Electron. **Quản lý mô hình…**
  mở cửa sổ Cài đặt AI riêng. Giữ mọi lựa chọn: Gemini (khóa Google), Claude,
  OpenAI, DeepSeek, Kimi, GLM, Qwen…, Codex CLI và máy chủ tự đặt.
- **Bỏ "Gemini" qua Genspark trong bản Lite.** Bản Lite không có đăng nhập
  Genspark nên lựa chọn này không hiện. Nếu cài đặt đã lưu đang chọn nó, bản
  Lite dùng nhà cung cấp đầu tiên đã có khóa (không thì Gemini, và hỏi khóa).
- **Dùng lại khóa của bản Electron.** Lần đầu chạy, nếu máy đã có cài đặt AI
  của DT Office bản Electron, bản Lite chép sang để thầy không phải nhập lại.
- **Tên "DT Office" trong Claude Desktop.** Máy chủ MCP báo tên "DT Office"
  thay cho "genoffice" ở cả hai bản. Bấm lại **Kết nối MCP với Claude…** sẽ đổi
  mục cũ "genoffice" thành "DT Office" (mục "genoffice" của chương trình khác
  được giữ nguyên). Sau đó khởi động lại Claude Desktop một lần.

## Chưa làm

- Cài đặt Kỹ năng (Skills) và Kho kiến thức nằm ở màn hình chính của bản
  Electron, bản Lite chưa có.
- Ứng dụng chưa ký, nên lần đầu phải mở bằng chuột phải → Mở.

## Kiểm tra tự động (Linux, Xvfb)

| Hạng mục                                     | Kết quả                           |
| -------------------------------------------- | --------------------------------- |
| MCP: liệt kê, đọc, chèn, lưu Word đang mở    | Đúng, trạng thái chưa lưu đúng    |
| MCP: tạo Excel mới, đặt ô, lưu               | Tệp trên đĩa có giá trị mới       |
| MCP: tạo, đọc, lưu PowerPoint                | Đúng                              |
| MCP khi ứng dụng chưa mở                     | Báo "DT Office is not running"    |
| Tên máy chủ MCP                              | "DT Office"                       |
| Khung AI trong Word, đổi mô hình, Cài đặt AI | Hiện và lưu đúng                  |
| Gửi câu hỏi tới Claude bằng khóa thử         | Tới được Anthropic (báo khóa sai) |
| Danh sách nhà cung cấp                       | Không có Genspark                 |
| Cài đặt cũ chọn Genspark                     | Chuyển sang Claude (đã có khóa)   |
| Rust, TypeScript, bài thử                    | Biên dịch sạch, các bài thử qua   |

## Thầy đã thử

Ngày 12/12/2026, thầy đánh giá chung bản Lite giai đoạn 5 trên Mac Apple
silicon là tốt. Thầy đã chọn Codex CLI trong cấu hình AI. Chưa có kết quả
riêng cho từng thao tác MCP hay từng loại tài liệu.

- **T1a · Nhãn AI.** Dù chọn Codex CLI, giao diện vẫn ghi “Gemini AI”.
  Đổi tên chung thành “Trợ lý AI”, giữ tên thật của từng nhà cung cấp trong
  cấu hình.
- **T1b · Mở tệp nặng chậm.** Đo từ lúc mở đến khi sửa được trên cùng một
  tệp và cùng máy, đối chiếu bản x64 qua Rosetta với bản arm64 của T2.
- **T1c · Đơ khi sửa và lưu.** Đo riêng độ trễ lúc sửa và thời gian từ khi
  bấm lưu đến khi thao tác lại được. Mở lại bản đã lưu để kiểm tra nội dung
  và bố cục. Chưa xác định nguyên nhân.

Thầy xác nhận tệp gặp lỗi T1b và T1c là DOCX 4,3 MB, đặc biệt chậm khi
sửa rồi lưu. Chưa nhận được tệp gốc để tái hiện. Cần kiểm tra lại hai mục
này trước khi cân nhắc thay Electron.

### Đo thử T1c trên Linux

Dùng DOCX mô phỏng 4.303.011 byte có 80 đoạn và 8 ảnh PNG. Đo bằng Node
26, lấy trung vị của 5 lần sau 1 lần làm nóng. Bộ xử lý DOCX đọc tệp mất
406 ms và tạo lại DOCX sau khi sửa đoạn đầu mất 421 ms. Riêng bước mã hóa
Base64 để gửi sang Rust mất 232 ms ở f6753c2 và 3 ms ở 81abcc8. Hai cách
cho cùng dữ liệu. Mở lại bản lưu xác nhận đoạn đầu đã sửa, 79 đoạn khác
giữ nguyên nội dung và cả 8 ảnh khớp từng byte.

Phép đo chưa bao gồm dàn trang, thao tác gõ, gửi qua WebKit và ghi đĩa trên
Mac. Bản sửa chỉ dùng cách mã hóa mới khi WebKit hỗ trợ. Chưa kết luận nguyên
nhân đơ hoặc thời gian lưu thực tế trên máy của thầy.
