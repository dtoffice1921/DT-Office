# Tauri cho Mac: báo cáo giai đoạn 1

Giai đoạn 1 dựng vỏ Tauri 2 chạy hai ứng dụng Markdown và HTML, kèm lớp
tương thích IPC, xuất PDF và workflow build bản macOS arm64. Bản Electron
không bị thay đổi. Mã nằm trong `apps/tauri`, hướng dẫn kỹ thuật ở
[apps/tauri/README.md](../../apps/tauri/README.md).

## Kết quả chính

| Hạng mục                       | Kết quả                                                                                                                                                                                       |
| ------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Vỏ Tauri chạy Markdown và HTML | Đạt. Giao diện web của hai ứng dụng và preload của chúng dùng lại nguyên vẹn, không sửa dòng nào.                                                                                             |
| Lớp tương thích IPC            | Đạt. Module `electron` được thay bằng shim JS; Rust trả lời theo đúng tên kênh cũ. Kênh chưa chuyển báo lỗi rõ tên.                                                                           |
| Mở, sửa, lưu                   | Đạt trên Linux/WebKitGTK: Markdown lưu lại giữ nguyên từng ký tự phần không sửa; đóng khi chưa lưu có hỏi Lưu / Không lưu / Hủy.                                                              |
| Xuất PDF                       | Đạt trên Linux/WebKitGTK (khổ A4, lề 0,6 inch, có in màu nền, ảnh, công thức KaTeX, bảng) và trên máy ảo macOS (tự xuất được PDF cho cả hai mẫu). Chưa so bằng mắt với bản Electron trên Mac. |
| Workflow build Mac             | `.github/workflows/tauri-mac.yml`: build `.app` + `.dmg` chưa ký, tự xuất PDF trên runner, đo so với bản Electron phát hành mới nhất.                                                         |

## Số liệu trên macOS

Đo tự động trên máy ảo macOS 26 arm64 của GitHub (lần chạy
[48695985697](https://github.com/dtoffice1921/DT-Office/actions/runs/48695985697)),
không phải máy của bạn. Máy ảo không có GPU nên số tuyệt đối sẽ khác, nhưng
hai bản được đo trên cùng một máy nên có thể so sánh với nhau. Bản Electron
dùng để so là v1.0.7, bản chính thức mới nhất (v1.1.0 đang là bản thử
nghiệm).

| Chỉ số                                         | DT Office Lite (Tauri)  | DT Office v1.0.7 (Electron) |
| ---------------------------------------------- | ----------------------- | --------------------------- |
| Gói tải về (`.dmg`)                            | 7,5 MB (7 463 275 byte) | 208 MB (207 926 198 byte)   |
| Dung lượng sau khi cài (`.app`)                | 8 MB                    | 572 MB                      |
| Thời gian tới cửa sổ đầu tiên (trung vị 3 lần) | 0,91 giây               | 2,10 giây                   |
| RAM sau 10 giây, mở một tệp `.md`              | 327 MB                  | 755 MB                      |

RAM tính cả các tiến trình WebKit của hệ thống mà bản Tauri dùng. Lần mở
đầu tiên trên máy ảo (chưa có bộ nhớ đệm) mất khoảng 7 giây mới hiện nội
dung; các lần sau khoảng 1 đến 3 giây.

Xuất PDF trên Mac chạy tự động, không cần thao tác:

| Tài liệu      | Kết quả                     |
| ------------- | --------------------------- |
| `sample.md`   | PDF hợp lệ, 1 trang, 119 KB |
| `sample.html` | PDF hợp lệ, 1 trang, 24 KB  |

Tệp PDF và ảnh trang đầu nằm trong artifact `tauri-mac-report` của lần chạy.
Chưa so bằng mắt với PDF của bản Electron trên Mac; việc này nằm trong danh
sách thử bên dưới.

Số đo tạm trên Linux trước đó (WebKitGTK, Xvfb): tệp chạy 8,6 MB, khoảng
0,9 giây tới khi hiện nội dung.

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
- chữ trong bản WebKit to hơn. Đã sửa, xem mục "Lề trang và cỡ chữ" bên dưới.

### Lề trang và cỡ chữ

Bản Electron gọi `printToPDF` với lề 0,6 inch, nhưng Chromium ưu tiên lề do
tài liệu tự đặt bằng `@page`. CSS in của Markdown đặt `@page { margin: 2cm }`
nên PDF Markdown của Electron có lề 2 cm. WebKit bỏ qua `@page` và dùng lề
0,6 inch, vì thế bản Lite có lề hẹp hơn. Bản Lite giờ đọc lề `@page` của
tài liệu và đặt lề in theo đó (không có thì dùng 0,6 inch như Electron).
Bản Lite cũng phóng tài liệu in theo tỷ lệ 0,9375 (`zoom`): WebKit in 1 px
CSS thành 0,8 pt (dàn trang rộng hơn 1,25 lần rồi thu lại), còn Chromium
thành 0,75 pt, nên trước khi sửa chữ của Lite to hơn khoảng 6,7% (12,8 pt so
với 12 pt).

Đo trên máy ảo macOS của GitHub sau khi sửa, cùng tệp mẫu, so với PDF do
chính bản Electron v1.0.7 xuất ra
([lần chạy 48726773533](https://github.com/dtoffice1921/DT-Office/actions/runs/48726773533)):

| PDF               | Lề trái (mm) | Lề trên (mm) | Lề phải (mm) | Cỡ chữ thân (pt) |
| ----------------- | ------------ | ------------ | ------------ | ---------------- |
| Electron, `.md`   | 20,1         | 31,6         | 51,5         | 12,0             |
| Lite, `.md`       | 20,0         | 31,8         | 51,5         | 12,0             |
| Electron, `.html` | 17,2         | 22,1         | 94,6         | 12,0             |
| Lite, `.html`     | 17,4         | 22,5         | 94,0         | 12,0             |

Lề phải đo tới cuối dòng chữ dài nhất, nên lề phải bằng nhau cũng cho thấy
dòng ngắt cùng chỗ.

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
   kéo app vào Applications. App chưa ký bằng chứng chỉ Apple nên macOS chặn
   lần mở đầu. Nếu báo "bị hỏng" (bản build trước 11/12 chưa có chữ ký
   ad-hoc) hoặc "không thể xác minh", chạy trong Terminal:
   `xattr -cr "/Applications/DT Office Lite.app"` rồi mở lại. Với bản build
   mới, có thể thay bằng Cài đặt hệ thống → Quyền riêng tư & Bảo mật → "Vẫn
   mở".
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
