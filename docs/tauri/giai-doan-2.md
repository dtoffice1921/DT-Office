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

Đo trên máy ảo macOS của GitHub (Apple Silicon), lần chạy
[48747613128](https://github.com/dtoffice1921/DT-Office/actions/runs/48747613128).
Bản Electron được dựng từ cùng mã nguồn, nên hai bên chạy đúng một phần Docs.

### Bố cục trên màn hình (74 tài liệu: corpus phân trang, truth Word, tệp mẫu)

| Phép đo                                     | Kết quả                                    |
| ------------------------------------------- | ------------------------------------------ |
| Cùng số trang với Electron                  | 71/74                                      |
| Cùng số trang và mỗi trang bắt đầu cùng chữ | 63/74                                      |
| Số trang bằng Word (67 tệp có đáp án Word)  | Electron 66/67, Lite 64/67                 |
| Phép đo "sự thật Word" đạt                  | Electron 232/237 (98%), Lite 202/237 (85%) |
| Phép đo Electron đạt mà Lite trượt          | 30 (chiều ngược lại: 0)                    |

Ba tệp khác số trang: `14-chinese-no-docgrid` (Lite 5, Electron 4),
`22-two-columns` (2 và 1), `24-header-footer-strips` (10 và 13). Lệch chữ đầu
trang thêm ở `10-cn-official-doc`, `15-mixed-content` và `render-grid-tail-fit`.
`sample-vatli.docx` khớp: 2 trang, mỗi trang bắt đầu cùng chữ.

Nguyên nhân chính đã tìm ra: WebKit làm tròn xuống chiều cao dòng về số nguyên
điểm ảnh CSS, Chromium thì giữ số lẻ. Một dòng Calibri 11 pt cao 17,92 px trên
Electron còn 17 px trên Lite (Times 12 pt: 16,96 px thành 16 px). Mỗi dòng ngắn
đi chưa tới 1 px, cộng dồn qua nhiều dòng thì một trang chứa được thêm dòng, nên
tài liệu dài hoặc dày chữ có thể lệch ngắt trang. Các phép đo truth trượt đều
lệch 0,75 đến 1,5 pt, đúng bội số của 1 px. Thử trên Linux cho thấy phóng to
nội dung bên trong lên 4 lần thì sai số còn dưới 0,25 px mỗi dòng, đây là hướng sửa
nếu đi tiếp.

### Xuất PDF (12 tệp, so từng chữ với PDF của Electron)

| Tệp                     | Trang (Electron / Lite) | Trang bắt đầu cùng chữ | Lệch dọc trung vị | Cỡ chữ thân bài |
| ----------------------- | ----------------------- | ---------------------- | ----------------- | --------------- |
| sample-vatli            | 2 / 2                   | 2/2                    | 1,8 mm            | 13 pt cả hai    |
| 01-simple-english       | 4 / 4                   | 2/4                    | 4,1 mm            | khớp            |
| 13-english-report       | 8 / 8                   | 2/8                    | 5,8 mm            | khớp            |
| 15-mixed-content        | 4 / 4                   | 1/4                    | 9,9 mm            | khớp            |
| 22-two-columns          | 1 / 2                   | 0/1                    | 20,9 mm           | khớp            |
| 24-header-footer-strips | 13 / 10                 | 2/13                   | 1,6 mm            | khớp            |

Lề trái, khổ giấy và cỡ chữ khớp ở cả 12 tệp. Chỗ chưa khớp: trên màn hình
`01-simple-english` và `13-english-report` có trang giống hệt Electron, nhưng
khi in, WebKit cắt trang liền một mạch thay vì theo từng tờ của bản xem trước,
nên mỗi trang trôi xuống khoảng 4 mm so với trang trước. Lỗi này nằm ở đường in
của bản Lite, không phải ở bố cục.

Đã thử thay phép thu nhỏ CSS bằng tỉ lệ in của hệ thống
(`NSPrintScalingFactor`): trên Mac chữ in ra 11,2 pt thay vì 12 và trang vẫn
trôi, nên đã bỏ. Hướng sửa tiếp theo: chụp PDF từng tờ xem trước riêng
(`WKWebView createPDF` theo khung của tờ) rồi ghép lại bằng pdf-lib, như bản
Electron đang ghép nhóm trang.

### Cổng 2

Bố cục màn hình gần với Electron ở phần lớn tài liệu (71/74 cùng số trang), lệch
ở tài liệu dài và đặc chữ do cách WebKit làm tròn chiều cao dòng. PDF xuất ra
khớp cỡ chữ và lề nhưng ngắt trang còn trôi. Ba lựa chọn:

1. Chấp nhận mức lệch hiện tại và đi tiếp giai đoạn 3.
2. Làm thêm giai đoạn 2b: sửa đường in PDF theo từng tờ và thử phóng to nội bộ
   để bớt lỗi làm tròn dòng, rồi đo lại.
3. Giữ phần Docs trên Electron.

## Giai đoạn 2b (thầy chọn lựa chọn 2)

### PDF theo từng tờ (macOS)

Bản Mac không còn in qua khâu chia trang của WebKit. Khi xuất hay in tài liệu
Word, khung xem chuyển sang kiểu in (`WKWebView.mediaType = "print"`), từng tờ
xem trước được chụp riêng bằng `createPDFWithConfiguration:` theo khung của tờ
(vẫn là PDF vector, chọn được chữ), rồi pdf-lib co từng tờ vừa khổ giấy và
ghép lại. Lệnh In đưa PDF đã ghép cho PDFKit mở hộp thoại in. Mỗi tờ là một
trang nên ngắt trang trùng với bản xem trước. Linux (WebKitGTK không có
`createPDF`) giữ đường in cũ; đã kiểm tra hai tài liệu xuất như trước.

Mã: `src-tauri/src/sheets_macos.rs`, các kênh `docs:sheets-media`,
`docs:sheets-capture`, `docs:print-pdf-document` trong `docs.rs`, và
`captureSheets`/`joinSheets` trong `src/compat/docs-handlers.ts`. Nếu máy không
chụp được (macOS cũ), bản Mac quay về đường in cũ.

### Làm tròn chiều cao dòng (bản thử, tắt sẵn)

`DTO_LAYOUT_SCALE=4` dàn trang mịn gấp 4 lần mức hiển thị: trên Mac là
page zoom 4 và vẽ khung xem ở 1/4 (`_setViewScale:`, API riêng của WebKit), nên
trang vẫn cùng cỡ trên màn hình. Dòng Calibri 11 pt (17,92 px) thành 17,75 px
thay vì 17 px.

Đo trên Linux (WebKitGTK, cửa sổ lớn gấp 4 thay cho việc thu nhỏ khung xem),
74 tài liệu:

| | Mức 1 | Mức 4 |
| --- | --- | --- |
| Ca truth Word đạt | 202/237 | 218/237 |
| Số trang bằng Word | 65/67 | 66/67 |

### Số liệu trên máy Mac Intel (run 48790264437, bản x64)

Ngày 11/12/2026 GitHub hết máy Mac chip M 8 lần liền, nên quy trình tạm dựng
bản x64 trên `macos-15-intel`. Bản này chạy trên Mac chip M qua Rosetta. Hai
bên (WebKit và Chromium) vẫn đo trên cùng một máy.

PDF theo từng tờ, so từng chữ với PDF của Electron dựng từ cùng mã nguồn:

| Tệp | Trang | Trang bắt đầu giống | Lệch dọc trang đầu mỗi tờ (mm) | Cỡ chữ thân |
| --- | --- | --- | --- | --- |
| sample-vatli | 2 / 2 | 2/2 | 0,01; 0,27 | 13 / 13 |
| 01-simple-english | 4 / 4 | 4/4 | 0,01; 0,28; 0,01; 0,28 | 12 / 12 |
| 03-mixed-lang | 3 / 3 | 2/3 | 0,55; 0,28; 0,01 | 12 / 12 |
| 13-english-report | 8 / 8 | 1/8 | 0,01; −11,6; −20,6 … | 12 / 12 |
| 24-header-footer-strips | 13 / 10 | 2/13 | | 11 / 11 |

Trước 2b (in qua WebKit, máy chip M), 01-simple-english chỉ có 2/4 trang bắt
đầu giống và trôi khoảng 4 mm mỗi trang. Giờ PDF đi đúng theo tờ xem trước: ở
tài liệu mà bản xem trước trên màn hình chia trang giống Electron thì không còn
trôi. Chỗ còn khác (13, 15, 24) là do chính bản xem trước chia trang khác: trang
1 của 13-english-report trong bản Lite chứa 350 chữ, Electron 324 chữ. Trên màn
hình, 24-header-footer-strips cũng là 10 trang. Đó là phần lỗi làm tròn chiều
cao dòng, chưa sửa. (So "trang bắt đầu giống" trên màn hình bị đánh lừa ở
13-english-report vì nhiều đoạn mở đầu bằng cùng một câu Lorem ipsum.)

Bố cục màn hình ở mức 1: 71/74 cùng số trang với Electron, 63/74 cùng trang bắt
đầu; ca truth Word Electron 232/237, Lite 199/237 (máy chip M trước đó: 202).

Mức thử `DTO_LAYOUT_SCALE=4` chưa dùng được trên Mac: `_setViewScale:` không
giữ bề rộng khung xem như mong đợi, nên trình soạn thảo tự thu nhỏ trang và các
ca truth đo theo pt sai đơn vị (Lite 132/237). Số khối lệch dưới 2 pt tăng từ
18 lên 37/74 và 24-header-footer-strips về đúng 13 trang, nhưng tài liệu tiếng
Trung xấu đi. PDF ở mức 4 ra chữ 3 pt vì khung chụp đã nhân thêm page zoom; nếu
tiếp tục thử thì bỏ phép nhân đó trong `sheets_macos::capture`. Cần một máy Mac
thật để thử tiếp, nên vẫn để tắt.

## Lỗi đã biết của bản Electron

Lỗi chuyển Word sang Markdown làm hỏng công thức là việc riêng, không sửa
trong giai đoạn này.
