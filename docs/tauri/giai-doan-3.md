# Tauri cho Mac: giai đoạn 3 (vỏ chung và phần Docs)

Giai đoạn 3 làm cho bản DT Office Lite dùng được hằng ngày với tệp Word: nhiều
tài liệu trong một cửa sổ, thoát máy không mất bài, mở được tệp có mật khẩu,
và các thao tác với hình ảnh. Bản Electron không bị thay đổi. Hướng dẫn kỹ
thuật ở [apps/tauri/README.md](../../apps/tauri/README.md).

Cổng 3 trong kế hoạch: Docs mở, sửa, lưu và in đúng như bản Electron.

## Đã làm

- **Tab.** Mở thêm tài liệu thì nó thành một tab của cửa sổ tài liệu đang
  dùng (tab gốc của macOS, giống Pages hay Finder). Menu **Cửa sổ** có thêm
  các lệnh của macOS: hiện thanh tab, gộp mọi cửa sổ, kéo tab ra cửa sổ
  riêng. Ai thích cửa sổ rời thì tắt ở **Hiển thị → Mở tài liệu thành tab**; máy
  nhớ lựa chọn này.
- **Thoát bằng Cmd+Q.** Trước khi thoát, mỗi tài liệu chưa lưu đều hỏi Lưu /
  Không lưu / Hủy, lần lượt từng cái. Bấm Hủy ở bất kỳ tài liệu nào thì máy
  không thoát.
- **Bản khôi phục.** Khi có chỉnh sửa chưa lưu, cứ 30 giây máy chép một bản
  vào thư mục dữ liệu của ứng dụng (`docs-autosave`). Lưu xong, hoặc đóng và
  chọn Không lưu, thì bản chép bị xóa. Nếu ứng dụng bị tắt ngang (treo, hết
  pin, Force Quit), lần mở tệp sau sẽ hỏi Khôi phục hay Bỏ qua, và nói rõ
  nếu tệp trên đĩa mới hơn bản chép. Bản chép của tệp có mật khẩu cũng được
  khóa bằng mật khẩu đó.
- **Tệp có mật khẩu.** Mở được tệp `.docx` đặt mật khẩu bằng Word (kiểu Agile
  và Standard); nhập sai thì báo sai mật khẩu. Đặt, đổi hoặc bỏ mật khẩu ở
  nút **Bảo vệ tài liệu** trên thanh công cụ, và lần lưu sau áp dụng. Tệp lưu ra được mã hóa
  AES-256 như Word 2013 trở lên. Đã thử chéo với thư viện của bản Electron:
  tệp do bên này khóa thì bên kia mở được, theo cả hai chiều, nội dung giống
  từng byte.
- **Menu chuột phải.** Bấm chuột phải trong thân tài liệu chỉ hiện menu của
  DT Office, không còn menu của WebKit chồng lên.
- **Hình ảnh.** Chèn ảnh từ tệp (PNG, JPG, GIF), Lưu ảnh thành tệp, và Chép
  ảnh (dán sang ứng dụng khác thành ảnh, dán lại vào tài liệu giữ cỡ và cách
  đặt ảnh).

## Chưa làm

- Chính tả: menu chuột phải của DT Office không có gợi ý sửa chính tả của
  WebKit.
- Thoát từ biểu tượng ở Dock (chuột phải → Thoát) chưa hỏi lưu; chỉnh sửa
  chưa lưu lúc đó còn lại dưới dạng bản khôi phục.
- Danh sách máy in, AI, trộn thư, xuất Markdown/HTML từ Docs (như giai đoạn
  2).
- Chép ảnh cần macOS cho phép trang ghi vào bộ nhớ tạm ngay lúc bấm; nếu bản
  Docs làm việc khác trước khi chép thì lệnh có thể không chạy. Cần thử trên
  máy thật.

## Kiểm tra tự động

| Hạng mục                                        | Kết quả                                       |
| ----------------------------------------------- | --------------------------------------------- |
| Mã hóa rồi giải mã, mật khẩu tiếng Việt         | Giống từng byte                               |
| Thư viện bản Electron khóa → bản Lite mở        | Giống từng byte (Agile và Standard)           |
| Bản Lite khóa → thư viện bản Electron mở        | Giống từng byte                               |
| Đổi mật khẩu giữa lúc đang lưu                  | Lần lưu sau vẫn áp dụng mật khẩu mới          |
| Menu chuột phải                                 | Chỉ chặn menu WebKit ở lần bấm DT Office nhận |
| Lưu ảnh từ đường dẫn tệp trên máy (`file:`)     | Bị từ chối, như bản Electron                  |
| Rust (Linux, Mac Intel, Mac chip M), TypeScript | Biên dịch sạch, 22 + 47 bài thử đều qua       |

## Thầy thử giúp trên Mac

1. Mở hai tệp Word: tệp thứ hai phải thành tab cạnh tệp đầu. Kéo tab ra thử.
2. Sửa cả hai tệp, không lưu, bấm Cmd+Q: phải hỏi lưu từng tệp.
3. Sửa một tệp, đợi hơn 30 giây, rồi Force Quit (Cmd+Option+Esc). Mở lại tệp
   đó: phải hỏi Khôi phục.
4. Mở một tệp đặt mật khẩu bằng Word, sửa, lưu, rồi mở lại bằng Word.
5. Bấm chuột phải trong bài: chỉ một menu hiện ra.
6. Chèn một ảnh từ tệp, rồi chuột phải vào ảnh: Lưu ảnh và Chép ảnh.
