# Handoff: sửa Cmd+Z qua lần lưu và làm gọn bản Electron (bản 1.1.1)

Cập nhật: 2026-12-18. Ghi chú bàn giao cho các thay đổi trong bản 1.1.1: Docs giữ lịch sử hoàn tác qua lần lưu, làm gọn bản đóng gói Electron, và một loạt sửa lỗi phân trang, đầu/chân trang trong Docs.

## Tình trạng

- Bản **1.1.1** nằm trên nhánh `release/1.1.0` (tag `v1.1.1`), ghi chú phát hành trong `RELEASE_NOTES.md`. Ngôn ngữ giao diện giữ nguyên 22 thứ tiếng.
- Đã đóng gói và chạy thử trên macOS arm64 (ký ad-hoc, chưa notarize): `DTOffice-1.1.1-arm64.dmg`, 171,7 MB.
- Thử tay trên bản đóng gói: Cmd+Z qua lần lưu, mở Word/Excel/PowerPoint/PDF/HWP, giao diện tiếng Việt đều đạt. Chưa thử Claude gọi MCP `dtoffice` từ một client thật.
- Phần làm gọn viết lại từ đầu, không lấy code của PR #13 (chỉ đọc để tham khảo hướng làm).

## Cách đóng gói và thử

```
git checkout release/1.1.0
nvm use 22
npm install
npm run dist:mac
```

- Tệp .dmg nằm trong `apps/shell/release`. Bản ký ad-hoc, chưa công chứng với Apple: lần đầu mở bằng chuột phải, chọn Open.
- Thử bản dev (không đóng gói): `npm run dev:docs`. Không dùng `npm run dev` (màn hình trắng, lỗi riêng có từ trước).

Nên thử:

1. Docs: gõ, xoá vài đoạn, Cmd+S, rồi Cmd+Z nhiều lần qua mốc lưu; lưu lại và mở tệp kiểm tra bố cục. Thêm tệp có bảng, chú thích, ảnh, ngắt section.
2. Mở Word, Excel, PowerPoint, PDF, HWP.
3. Giao diện tiếng Việt hiện đúng.
4. Claude gọi MCP `dtoffice` được (`<DTOffice.app>/Contents/Resources/cli/dtoffice mcp`).

## Phần 1: sửa Cmd+Z không lùi qua lần lưu (Docs)

Lỗi: trong Docs, sau khi lưu (Cmd+S), Cmd+Z không hoàn tác được những gì đã gõ hoặc xoá trước lần lưu.

### Nguyên nhân

Hàm `saveOnce` trong `apps/docs/src/renderer/file-actions.ts`, sau khi lưu, đọc lại tệp vừa ghi và vá tài liệu đang mở cho khớp tệp (thường chỉ đổi thuộc tính như chỉ số đoạn gốc `docxIndex`). Vá xong nó gọi `resetEditorHistory(editor)`, tức là xoá hẳn lịch sử hoàn tác, nên Cmd+Z dừng ngay ở lần lưu.

Không thể chỉ bỏ dòng xoá lịch sử: các bước hoàn tác cũ còn giữ mốc của tệp trước khi lưu (chỉ số đoạn gốc, chữ ký bảng, số chú thích, mã liên kết và ảnh). Nếu khôi phục bằng mốc cũ rồi lưu lại, tệp có thể ra sai, ví dụ một đoạn được khôi phục lấy mất ngắt section của đoạn bên cạnh.

### Đã sửa gì

1. Tệp mới `apps/docs/src/renderer/history-anchor-rebase.ts`:
   - `savedAnchors(live, next, savedNotes)`: ghép tài liệu trước khi vá với tài liệu đọc lại từ tệp, ra bảng đổi mốc cũ sang mốc mới (đoạn, bảng, chú thích, liên kết, ảnh).
   - `rebaseHistoryStep(step, schema, anchors)`: dịch một bước hoàn tác sang mốc mới. Mốc không còn trong tệp thì bỏ để lúc lưu sinh lại. Trả `null` nếu bước đó sẽ đưa lại một đối tượng nhúng hoặc chú thích mà tệp đã lưu không còn giữ.
   - `keepHistoryAcrossSave(editor, live, next, savedNotes)`: dịch cả lịch sử hoàn tác và làm lại. Lịch sử chỉ bị cắt ở bước không dịch được (giữ các bước mới hơn). Nếu không ghép được hai tài liệu thì trả `false`.
2. `apps/docs/src/renderer/file-actions.ts` (`saveOnce`): khi vá tại chỗ thành công, gọi `keepHistoryAcrossSave` thay cho `resetEditorHistory`; nếu hàm trả `false` thì vẫn xoá lịch sử như cũ. Nhánh dựng lại toàn bộ tài liệu (`setContent`) giữ nguyên, vẫn xoá lịch sử.
3. Tệp test mới `apps/docs/tests/undo-across-save.test.ts`.

Không có chuỗi giao diện mới.

### Giới hạn còn lại

Cmd+Z vẫn dừng ở lần lưu trong hai trường hợp:

1. Lưu xong app phải dựng lại toàn bộ tài liệu (tệp đọc lại khác quá nhiều so với tài liệu đang mở). Trên 28 tệp mẫu của bộ test phân trang, trường hợp này không xảy ra.
2. Bước cần hoàn tác sẽ đưa lại một đối tượng nhúng (OLE, biểu đồ) hoặc chú thích mà tệp đã lưu không còn giữ. Lịch sử dừng trước bước đó để tránh lưu ra tệp hỏng.

Test riêng: `apps/docs/tests/undo-across-save.test.ts`, 18 bài, lưu và đọc lại tệp .docx thật rồi kiểm tra tệp ghi ra sau khi hoàn tác.

## Phần 2: làm gọn bản Electron

### Đã làm gì (3 phần)

1. **Chỉ giữ gói ngôn ngữ Chromium tiếng Anh và tiếng Việt** (`apps/shell/electron-builder.cjs`, `ELECTRON_LANGUAGES`). Trước đây giữ 25 gói. Các gói này chỉ dịch vài chữ có sẵn của Chromium (menu chuột phải của ô nhập, hộp thoại hệ thống); giao diện DT Office vẫn dịch đủ 22 thứ tiếng như cũ.
   - Vì bỏ bớt gói, `app.getLocale()` không còn báo đúng tiếng của máy, nên app đọc tiếng từ `app.getPreferredSystemLanguages()` qua hàm mới `langFromSystem` (`packages/i18n/src/index.ts`, dùng ở `apps/shell/src/main/index.ts`).
2. **Bỏ tệp trùng**:
   - `rhwp_bg.wasm` (12 MB, đọc tệp .hwp) không chép thêm vào `Resources/wasm` nữa; app đọc bản có sẵn trong `Resources/cli/node_modules/@rhwp/core` (`packages/hwp2docx/src/hwp.ts`, hàm `packagedRhwpWasmPath`, vẫn tìm chỗ cũ nếu không thấy).
   - Sau khi đóng gói, tệp giống hệt nhau trong `Resources/modules/*` (phông Carlito, pdf.worker...) được thay bằng liên kết tới bản đầu tiên (`linkDuplicateModuleAssets`, không làm trên Windows).
3. **Lưu mã JavaScript gọn hơn trong bộ nhớ** (`tools/one-byte-js.cjs`, gọi từ `beforePack`). V8 giữ mã nguồn của mỗi tệp JS trong RAM; chỉ cần một chữ ngoài bảng Latin-1 (chữ Việt, emoji, dấu gạch dài) là cả tệp tốn gấp đôi. Trước khi đóng gói, các tệp lớn (từ 512 KB) của giao diện Docs/Sheets/Slides/PDF/Markdown/HTML, giao diện shell và dòng lệnh `dtoffice` (máy chủ MCP) được viết lại bằng mã thoát `\uXXXX`. Chạy giống hệt, chỉ khác cách viết. Phần main của shell để nguyên vì đo không thấy bớt RAM.
   - Muốn so sánh khi không viết lại: đặt `DTOFFICE_KEEP_WIDE_BUNDLES=1` lúc đóng gói.
   - Thêm `acorn` và `esbuild` vào devDependencies gốc (đều đã có trong cây phụ thuộc, không tải thêm gì).

Đã thử và **bỏ**: bật bộ nhớ đệm mã đã dịch của Node khi mở app. Không mở nhanh hơn rõ (khoảng 25 ms) mà tiến trình chính tốn thêm khoảng 6 MB RAM.

### Số đo trên Linux x64 (bản đóng gói thư mục, cùng một máy, chạy xen kẽ)

|                                      | Trước   | Sau                                     |
| ------------------------------------ | ------- | --------------------------------------- |
| Dung lượng cài                       | 523 MB  | 491 MB (−32 MB)                         |
| Tệp nén zip                          | 191 MB  | 179 MB (−12 MB)                         |
| RAM tab Excel (tiến trình giao diện) | 149 MB  | 119 MB (−30 MB)                         |
| RAM tổng khi mở 1 tệp Excel          | ~728 MB | ~690 MB                                 |
| RAM tab Word (tiến trình giao diện)  | 160 MB  | 152 MB (−8 MB)                          |
| RAM tổng khi mở 1 tệp Word           | ~538 MB | ~540 MB (không đổi rõ, dao động ±10 MB) |
| RAM máy chủ MCP `dtoffice mcp`       | ~205 MB | ~185 MB (−20 MB)                        |
| Cửa sổ hiện ra                       | ~500 ms | ~495 ms (không đổi)                     |
| Tài liệu Word hiện xong              | ~850 ms | ~760 ms                                 |

### Số đo trên macOS arm64

So bản 1.1.0 đóng gói ngày 16/12 (trước khi làm gọn) với bản 1.1.1. Dung lượng: .dmg 184,1 MB → 171,7 MB, app đã cài 482 MB → 450 MB.

Cả hai app chép từ .dmg ra đĩa, mỗi bản 5 lượt chạy xen kẽ (bỏ một lượt khởi động đầu), lấy trung vị. App được khởi chạy bằng Playwright với hồ sơ người dùng mới mỗi lượt. RAM là `footprint` của macOS (cột Bộ nhớ trong Activity Monitor), cộng mọi tiến trình của app, đo 10 giây sau khi tài liệu hiện. Tệp mẫu: `e2e/assets/cover-photo-with-textboxes.docx` và `apps/sheets/fixtures/generated/compatibility-basic.xlsx`.

|                                | 1.1.0 (16/12) | 1.1.1        |
| ------------------------------ | ------------- | ------------ |
| RAM tab Excel                  | 405 MB        | 364 MB (−41) |
| RAM tổng khi mở 1 tệp Excel    | 801 MB        | 758 MB (−43) |
| RAM tab Word                   | 265 MB        | 253 MB (−12) |
| RAM tổng khi mở 1 tệp Word     | 582 MB        | 567 MB (−15) |
| RAM giao diện shell            | 47 MB         | 45 MB        |
| RAM máy chủ MCP `dtoffice mcp` | 139 MB        | 122 MB (−17) |
| Cửa sổ hiện ra (mở tệp Word)   | 726 ms        | 710 ms       |
| Tài liệu Word hiện xong        | 1.143 ms      | 1.128 ms     |
| Cửa sổ hiện ra (mở tệp Excel)  | 827 ms        | 830 ms       |
| Bảng Excel hiện xong           | 971 ms        | 974 ms       |

- Chênh lệch giữa các lượt nhỏ (RAM tab ±2 MB, thời gian ±15 ms), nên phần RAM giảm là thật; tốc độ mở coi như không đổi.
- Tiến trình chính (khoảng 184 MB với Word, 207 MB với Excel) và GPU không đổi.
- Thời gian tính từ lúc Playwright khởi chạy app (có thêm cổng gỡ lỗi), nên chỉ dùng để so hai bản, không phải thời gian mở thật bằng chuột. Bản 16/12 chưa có các sửa Docs của Phần 1 và Phần 3.

## Phần 3: sửa phân trang, đầu/chân trang trong Docs

### Xoá để kéo phần sau lên thì trang bị co ngắn

Lỗi: có một đoạn chỉ chứa ngắt trang (`w:br` page) trước tiêu đề. Đặt con trỏ ở đầu tiêu đề rồi xoá lùi thì trang trước co ngắn lại, dấu góc lề lệch, tiêu đề vẫn ở trang sau và mất định dạng tiêu đề (cấp dàn ý, khoảng cách).

Đã sửa:

1. `apps/docs/src/renderer/App.tsx`: khoảng giữa hai trang nằm trong một đoạn nay cũng bù đủ chiều cao trang (`paddedMetrics`), như các kiểu khác.
2. `editor/pagination-gaps.ts` (`corners`) và `styles.css`: dấu góc lề tính theo lề của đúng trang đó. Trước đây tài liệu có cả trang dọc lẫn trang ngang thì góc phải nằm ngoài trang dọc.
3. `editor/page-break.ts` (`removePageBreakParagraph`): xoá ở đầu đoạn đứng sau đoạn chỉ có ngắt trang thì bỏ luôn ngắt trang, đoạn sau giữ nguyên định dạng. Không áp dụng khi đoạn đó kết thúc một section; khi bật theo dõi thay đổi thì vẫn chỉ đánh dấu xoá.

Test: `apps/docs/tests/page-break-paragraph-delete.test.ts`, `e2e/docs-page-break-in-paragraph.spec.ts`.

### Màn hình nhảy sau khi xoá hoặc gõ

Lỗi: ở mức thu phóng đúng 100%, sau khi xoá để kéo một phần lên hoặc gõ vào một ô bảng, màn hình nhảy xuống vài nghìn px. Mỗi lần dàn trang lại, app ẩn các khoảng ngắt trang để đo; trình duyệt tự bù vị trí cuộn nhưng đôi khi chỉ bù một chiều. App chỉ trả lại vị trí cuộn khi mức thu phóng khác 100%.

Đã sửa: `editor/hold-scroll.ts` (gọi trong `remeasure` của `App.tsx`) luôn trả lại vị trí cuộn. Nếu dòng có con trỏ chuyển sang trang khác và ra khỏi màn hình thì màn hình đi theo, giữ con trỏ ở đúng độ cao cũ.

Test: `apps/docs/tests/hold-scroll.test.ts`, `e2e/docs-edit-keeps-scroll.spec.ts` (bản cũ trượt: lệch 12.083 px).

### Cỡ chữ số trang và đầu trang lệch lúc kéo lên

Cỡ số trang, có ba lỗi chồng nhau:

1. Lưu tệp làm mất định dạng của số trang: `packages/docx-engine/src/patch.ts` ghi trường PAGE, NUMPAGES, SECTIONPAGES không kèm định dạng. Nay cả trường mang định dạng của nó.
2. Khung sửa vẽ số trang theo cỡ của chữ bên cạnh chứ không theo cỡ thật. Đã sửa ở `layoutParaOf` (`editor/para-layout-spec.ts`); ô cỡ chữ cũng để trống khi các cỡ khác nhau (`text-style-resolve.ts`).
3. Bấm vào ô cỡ chữ của thanh nổi thì khung sửa đầu/chân trang bị đóng, cỡ mới không được áp dụng. Đã thêm `.mini-toolbar` vào `KEEP_OPEN_SELECTOR` (`editor/hf-editor.ts`).

Lưu ý: số trang không ghi cỡ riêng thì lấy cỡ của kiểu Normal. Tài liệu có chân trang riêng theo từng section phải đặt lại cỡ ở từng section.

Đầu trang lệch: khi xoá hoặc thêm một đoạn, nội dung dịch ngay nhưng khung trang chờ lần dàn trang sau khoảng 0,4 giây. Nay `onDocUpdate` trong `App.tsx` dàn trang ngay trước khi vẽ, nếu lần dàn trước không quá 250 ms. Giữ phím liên tục thì vẫn chờ như cũ.

Test thêm trong `hf-section-pages.test.ts`, `hf-editor.test.ts`, `e2e/docs-edit-keeps-scroll.spec.ts`.

### Chân trang biến mất sau khi đổi cỡ chữ

Chọn hết chân trang của một trang rồi đặt cỡ mới: dòng đó trống trên màn hình, các trang khác giữ cỡ cũ, Cmd+Z không hiện lại. Tệp lưu ra vẫn đúng. Lỗi lộ ra sau khi ô cỡ chữ của thanh nổi có tác dụng trong chân trang.

- Khoảng ngắt trang chỉ được vẽ lại khi chữ ký `hfKey` đổi, mà chữ ký đó chỉ tính nội dung chữ, không tính định dạng. `hfValueSig` (`editor/hf-dom.ts`) tính cả định dạng. `startGapHfEdit` (`App.tsx`) luôn trả lại nội dung dải chữ khi thoát, kể cả sau khi đã ghi.
- Chân trang, đầu trang nằm ở chỗ ngắt giữa một đoạn văn hoặc giữa bảng không nhận chuột, nên không mở được để sửa (có từ trước): `.page-gap-hf` bật lại `pointer-events` (`styles.css`).
- Chọn hết một dòng có định dạng đồng nhất thì thanh nổi không hiện (có từ trước), vì `MiniToolbar` chỉ vẽ lại khi định dạng đổi: thêm `selectionKey`.
- Test: `e2e/docs-footer-format-redraw.spec.ts`, `hf-page-mark.test.ts`, `mini-toolbar.test.ts`.

### Mất hoàn tác và nhảy trang khi lưu sau khi sửa chân trang

Sửa chân trang, kéo một phần phía sau lên, Cmd+Return, rồi lưu (tay hoặc tự động): màn hình nhảy xa, nút hoàn tác mờ, Cmd+Z không chạy. Không sửa chân trang trước đó thì không bị.

- Bước hoàn tác của đầu/chân trang và của thiết lập trang nằm trong thuộc tính tài liệu `hfHistory`, `sectionHistory`. `rebaseAttrsInPlace` so cả thuộc tính này với tệp vừa lưu nên luôn thấy khác, rồi nạp lại toàn bộ và xoá lịch sử. Nay chỉ so nội dung.
- Hai thuộc tính đó trỏ tới số thứ tự đoạn của tệp cũ. `history-doc-attrs.ts` (mới) viết lại chúng theo tệp vừa lưu; `keepHistoryAcrossSave` gọi nó. Hoàn tác chân trang, lề trang qua lần lưu nay trả đúng bản cũ và lần lưu sau ghi đúng. Không ghép được (số section đổi, hoặc có bật Link to Previous) thì hoàn tác dừng ở bước đó.
- `saveOnce` lấy trạng thái sau khi chân trang đang mở đã ghi lại (`pending`), không dùng `ctx` chụp từ trước.
- Hoàn tác bước chỉ sửa đầu/chân trang hoặc thiết lập trang không còn kéo màn hình về con trỏ cũ: `DocUndoRedo` (`editor/hf-history.ts`).
- Cmd+Return dàn trang ngay trước khi vẽ (`movesPages`); dòng có con trỏ bị mép dưới cắt thì màn hình đi theo (`hold-scroll.ts`).
- Test: `history-doc-attrs.test.ts` (mới), `hold-scroll.test.ts`, bài thứ ba trong `e2e/docs-footer-format-redraw.spec.ts`.

### Chân trang mất kiểu đoạn khi lưu

Lỗi: sửa chân trang (ví dụ đổi cỡ chữ) rồi lưu thì đoạn đó mất `pStyle` (ví dụ kiểu Footer). Mở lại, đoạn rơi về khoảng cách của Normal: thêm `w:after="200"`.

- Nguyên nhân: định dạng đoạn đọc vào khung sửa là giá trị đã tính qua kiểu và mặc định của tài liệu. Lúc lưu, `headerFooterPartXml` (`packages/docx-engine/src/patch.ts`) dựng lại `w:pPr` chỉ từ giá trị đó, nên mất `pStyle` và các thuộc tính chưa mô hình hoá.
- Đã sửa: bộ đọc giữ `w:pPr` gốc của từng đoạn cùng định dạng đọc được (`HfParagraph.parsedPPr`). Lúc lưu, đoạn không đổi định dạng ghi lại đúng từng byte `w:pPr` gốc. Đoạn có đổi chỉ ghi lại những nhóm đã đổi (`changedPPrTags` trong `generate.ts`, rồi `mergePPrFormat` với `onlyTags`). Đoạn mới gõ thêm bằng Enter lấy `w:pPr` của đoạn nó tách ra, như Word.
- Test: `packages/docx-engine/tests/hf-para-ppr-keep.test.ts` (mới, 4 bài, cả 4 trượt trên mã cũ), thêm 1 bài trong `apps/docs/tests/hf-editor.test.ts` (đi qua khung sửa chân trang rồi lưu). Sửa 1 bài trong `header-footer-rich.test.ts`: nay `w:pBdr` gốc có cạnh `nil` được giữ nguyên, bài chỉ còn kiểm tra không cạnh nào thành đường kẻ thật.

### Ghi nhận khi chạy thử app trên macOS

- Playwright treo lúc mở app nếu bật quay video (`recordVideo` trong `e2e/helpers.ts`); bỏ quay video thì chạy được.
- Trong `e2e/docs-pagination-invariants.spec.ts`, 2 trên 20 bài trượt cả trước và sau các sửa này: `bottom-float-section-break`, `geo-float-table-split-boxes`.

## Test

Trên macOS arm64, Node 22.24.0:

- Typecheck đạt cả 31 gói.
- `npm test` toàn kho (cần Google Chrome hoặc `CHROME_PATH` cho test `html2docx`): 31 gói, 2.201 tệp, 25.001 bài đạt, 26 bỏ qua, 0 trượt; thêm 326 bài Rust của `sheets` (`native/xlsx-engine`) đạt.
- Sau sửa lỗi chân trang mất kiểu đoạn: docx-engine 224 tệp, 2.238 bài đạt; Docs 522 tệp, 6.108 bài đạt; CLI 591 bài đạt; Shell 1.350 bài đạt.
- Shell có bài mới `one-byte-js.test.ts`, và trong `packaged-cli-version.test.ts`: gói ngôn ngữ, viết lại tệp lớn, liên kết tệp trùng. i18n có bài cho `langFromSystem`, hwp2docx có `rhwp-wasm-path.test.ts`.
- Lint: mã nguồn 0 lỗi. `eslint.config.mjs` nay bỏ qua các thư mục nháp `_scratch-*` (không đưa vào git).
- `npm run format:check`, `check:english-comments`, `check:inline-rules`, `check:theme-colors`: đạt.
- Chạy bản đóng gói: mở được .docx, .xlsx (công thức tính đúng), .pptx, .pdf, .hwp (chuyển sang .docx); giao diện tiếng Việt khi máy để tiếng Việt, tiếng Anh khi để tiếng Anh; không có lỗi trong console. MCP: `initialize`, `tools/list` (32 công cụ), `info` chạy được qua chính Electron của bản đóng gói.

## Bước tiếp theo

1. Thử Claude gọi MCP `dtoffice` từ một client thật.
2. Hai bài pagination e2e trượt từ trước (`bottom-float-section-break`, `geo-float-table-split-boxes`).
3. Chưa dựng .dmg trên GitHub Actions.
4. Việc còn tồn khác của bản Electron:
   - Màn hình trắng khi chạy `npm run dev` (tạm dùng `npm run dev:docs`).
   - Chạy 13 bài thử app.
   - Lỗi công thức khi chuyển Word sang Markdown.
