# Tauri cho Mac: báo cáo giai đoạn 1

Giai đoạn 1 dựng vỏ Tauri 2 chạy hai ứng dụng Markdown và HTML, kèm lớp
tương thích IPC, xuất PDF và workflow build bản macOS arm64. Bản Electron
không bị thay đổi. Mã nằm trong `apps/tauri`, hướng dẫn kỹ thuật ở
[apps/tauri/README.md](../../apps/tauri/README.md).

## Kết quả chính

| Hạng mục                       | Kết quả                                                                                                                               |
| ------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------- |
| Vỏ Tauri chạy Markdown và HTML | Đạt. Giao diện web của hai ứng dụng và preload của chúng dùng lại nguyên vẹn, không sửa dòng nào.                                     |
| Lớp tương thích IPC            | Đạt. Module `electron` được thay bằng shim JS; Rust trả lời theo đúng tên kênh cũ. Kênh chưa chuyển báo lỗi rõ tên.                   |
| Mở, sửa, lưu                   | Đạt trên Linux/WebKitGTK: Markdown lưu lại giữ nguyên từng ký tự phần không sửa; đóng khi chưa lưu có hỏi Lưu / Không lưu / Hủy.      |
| Xuất PDF                       | Đạt trên Linux/WebKitGTK (khổ A4, lề 0,6 inch, có in màu nền, ảnh, công thức KaTeX, bảng). Trên macOS: xem mục "Số liệu trên macOS".  |
| Workflow build Mac             | `.github/workflows/tauri-mac.yml`: build `.app` + `.dmg` chưa ký, tự xuất PDF trên runner, đo so với bản Electron phát hành mới nhất. |

## Số liệu trên macOS

Chưa có: workflow macOS chưa chạy được vì nhánh chưa đẩy lên GitHub (phiên
làm việc chưa có quyền ghi vào repo). Khi workflow chạy, phần tóm tắt của lần
chạy sẽ có dung lượng `.dmg`, kết quả xuất PDF trên Mac, thời gian mở cửa sổ
đầu và RAM của cả bản Tauri lẫn bản Electron phát hành mới nhất.

Số đo tạm trên Linux (chỉ để tham khảo, không phải máy đích):

| Chỉ số                                     | Bản Tauri (Linux, release)                  | Bản Electron v1.1.0 (macOS arm64) |
| ------------------------------------------ | ------------------------------------------- | --------------------------------- |
| Tệp chạy                                   | 8,6 MB (đã nhúng giao diện Markdown + HTML) | —                                 |
| Gói tải về                                 | chưa có `.dmg`                              | 184 MB (`.dmg`)                   |
| Từ lúc chạy tới khi tài liệu hiện nội dung | khoảng 0,9 giây (Xvfb, dựng hình bằng CPU)  | chưa đo                           |

## Xuất PDF: cách làm và so sánh

Tauri không có `printToPDF`. Bản Tauri nạp tài liệu cần in vào một cửa sổ
ẩn, chờ phông chữ và ảnh tải xong, rồi:

- trên macOS gọi `WKWebView printOperationWithPrintInfo:` với chế độ lưu
  thành tệp (`NSPrintSaveJob`), khổ A4, lề 0,6 inch, bật in màu nền;
- lệnh In dùng cùng đường đó nhưng mở hộp thoại in của hệ thống (có nút
  "Lưu thành PDF").

So sánh trên Linux, cùng một tài liệu in, giữa WebKitGTK (bản Tauri) và
Chromium (engine của `printToPDF` trong Electron):

- bố cục, ngắt dòng, bảng, khối mã, ảnh, công thức: giống nhau;
- chữ trong bản WebKit to hơn khoảng 15%. Đây là khác biệt về tỷ lệ in của
  WebKit, cần đo lại trên WebKit của macOS. Nếu vẫn lệch, chỉnh tỷ lệ in
  (`scalingFactor` của `NSPrintInfo`) là đủ, không phải đổi cách làm.

## Những gì chưa chuyển (báo lỗi rõ hoặc trả rỗng)

- AI: trò chuyện, tạo ảnh, đặt tên tệp bằng AI. Bảng AI được ẩn mặc định.
- Wiki của Markdown (liên kết `[[...]]`, backlink, đồ thị): trả kết quả rỗng.
- Dán/chèn ảnh vào Markdown, máy chủ ảnh, xuất PNG.
- HTML: xuất Word, xuất HTML một tệp, trình chiếu trong tab mới.
- Kéo thả tệp để mở, thanh tab (mỗi tài liệu là một cửa sổ riêng).

## Phát hiện kỹ thuật

1. **URL `md-asset:///` không qua được Tauri.** Bộ xử lý scheme của Tauri
   nhận `http::Uri`, mà kiểu này từ chối URL không có host. Bản Tauri tự đổi
   sang `md-asset://local/...` trong DOM (renderer vẫn thấy dạng cũ). Khi
   bỏ hẳn Electron, nên sửa gốc trong `localImage.ts`.
2. **Cửa sổ ẩn không chạy `requestAnimationFrame`.** Bước chờ trước khi in
   dùng `setTimeout`.
3. **IPC và tải scheme của Tauri không theo thứ tự.** Bản xem trước HTML chờ
   30 ms trước khi trả trang để kịp nhận nội dung mới.

## Việc cần bạn thử trên Mac

1. Tải artifact `DT-Office-Lite-macos-arm64` từ lần chạy workflow, mở `.dmg`,
   kéo app vào Applications. Lần đầu: chuột phải → Mở, hoặc chạy
   `xattr -dr com.apple.quarantine "/Applications/DT Office Lite.app"`.
2. Mở một tệp `.md` thật có công thức và ảnh. Sửa, lưu (Cmd+S), mở lại.
3. Tệp → Xuất PDF (Cmd+Shift+E). So với PDF bản Electron xuất cùng tệp:
   cỡ chữ, ngắt trang, ảnh, công thức.
4. Tệp → In (Cmd+P): hộp thoại in có hiện không, xem trước có đúng không.
5. Làm lại bước 2–4 với một tệp `.html`.
6. Đo trên máy bạn (thoát DT Office, Safari, Mail trước):
   `apps/tauri/scripts/mac/measure.sh "/Applications/DT Office.app" "/Applications/DT Office Lite.app"`.

## Cổng 1: điều kiện sang giai đoạn 2

- Xuất PDF trên macOS cho kết quả chấp nhận được so với bản Electron.
- Dung lượng, RAM, thời gian mở thấp hơn bản Electron.
- Không có lỗi chặn khi mở, sửa, lưu Markdown và HTML.
