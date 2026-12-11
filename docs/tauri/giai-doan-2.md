# Tauri cho Mac: báo cáo giai đoạn 2 (phần Docs)

Giai đoạn 2 đưa phần soạn Word (Docs) vào bản DT Office Lite chạy trên Tauri
và đo bố cục của nó trên WebKit, so với bản Electron (Chromium) và với Word.
Bản Electron không bị thay đổi. Hướng dẫn kỹ thuật ở
[apps/tauri/README.md](../../apps/tauri/README.md).

## Đã làm

- Bản Lite mở, sửa, lưu tệp `.docx` bằng đúng giao diện Docs của bản Electron
  (không sửa dòng nào của phần Docs). Màn hình chính có thêm thẻ **W**.
- Xuất PDF và In: phần Docs in chính cửa sổ của nó, đúng khổ giấy của tài
  liệu, lề 0. WebKit in một điểm ảnh CSS thành 0,8 pt còn Chromium in thành
  0,75 pt, nên bản Lite thu lại 0,9375 lần khi in để cỡ chữ và lề bằng bản
  Electron. Liên kết nội bộ trong PDF (mục lục) được giữ.
- Đóng cửa sổ khi chưa lưu vẫn hỏi Lưu / Không lưu / Hủy.
- Bộ đo bố cục (`apps/tauri/src/probe`): đếm trang, lấy chữ đầu mỗi trang, vị
  trí từng khối, và chạy các "sự thật Word" (truth fixtures) đã ghi sẵn trong
  `packages/docx-engine/tests/fixtures/truths`. Cùng một bộ đo chạy trong bản
  Lite (WebKit) và bản Electron dựng từ cùng mã nguồn (Chromium).
- So PDF từng từ (`apps/tauri/scripts/layout/pdf-compare.py`): số trang, khổ
  giấy, từ nằm cùng trang, trang bắt đầu bằng cùng từ, độ lệch vị trí từ (mm)
  và cỡ chữ thân bài.
- Tệp thử tiếng Việt `apps/tauri/tests/fixtures/sample-vatli.docx`: phiếu học
  tập Vật lí 10 (Times New Roman 13 pt, A4, công thức, bảng, đầu trang, chân
  trang có số trang, ngắt trang).

Chưa chuyển trong phần Docs: tệp có mật khẩu, danh sách máy in (In đi qua hộp
thoại in của macOS), AI, kiểm tra chính tả, trộn thư, khôi phục sau khi treo,
menu chuột phải riêng (hiện menu mặc định của WebKit).

## Kiểm tra trên Linux (WebKitGTK)

| Hạng mục                             | Kết quả                                                                                             |
| ------------------------------------ | --------------------------------------------------------------------------------------------------- |
| Xuất PDF `sample-vatli.docx`         | 2 trang A4, chữ thân bài 13 pt, dấu tiếng Việt, công thức, bảng, đầu và chân trang hiển thị đúng    |
| Lề trái `kitchen-sink.docx`          | 71,97 pt (lề 1 inch của tài liệu là 72 pt)                                                          |
| Truth `anchor-overhang-keeps-offset` | 13 trang, 16/16 phép đo nằm trong dung sai so với Word                                              |
| Số trang so với Word                 | 3/3 tệp corpus thử khớp số trang; chữ đầu trang lệch ở tệp tiếng Trung vì máy Linux thiếu phông Mac |

Đo chính thức phải làm trên macOS vì Word, bản Electron và bản Lite đều dùng
bộ phông của Mac. Workflow `.github/workflows/tauri-mac.yml` chạy toàn bộ phép
đo trên máy ảo macOS và ghi kết quả vào phần tóm tắt của lần chạy và artifact
`tauri-mac-report` (`layout.md`, `docx-pdf/`).

## Số liệu trên macOS

(Điền sau lần chạy CI đầu tiên của nhánh này.)

## Lỗi đã biết của bản Electron

Lỗi chuyển Word sang Markdown làm hỏng công thức là việc riêng, không sửa
trong giai đoạn này.
