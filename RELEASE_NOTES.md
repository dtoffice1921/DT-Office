# Ghi chú phát hành DTOffice

## 1.1.1

### Sửa lỗi Docs (Word)

- **Hoàn tác qua lần lưu:** sau khi lưu (Cmd+S hoặc tự lưu), Cmd+Z vẫn hoàn tác được những gì đã gõ, xoá trước đó, kể cả sửa đầu/chân trang và thiết lập trang. Bước hoàn tác được chuyển sang mốc của tệp vừa lưu nên lưu lại vẫn ra tệp đúng.
- **Giữ vị trí cuộn và bố cục:** lưu, gõ hoặc xoá không còn làm màn hình nhảy xa (lỗi ở mức thu phóng 100%), Cmd+Return và thêm, xoá đoạn dàn trang ngay nên khung trang không còn lệch so với nội dung.
- **Xoá lùi qua ngắt trang:** xoá ở đầu tiêu đề đứng sau đoạn chỉ có ngắt trang thì bỏ ngắt trang, tiêu đề giữ nguyên định dạng; trang trước không còn bị co ngắn, dấu góc lề tính theo lề của từng trang (tài liệu có cả trang dọc và ngang).
- **Đầu/chân trang:** số trang (PAGE, NUMPAGES, SECTIONPAGES) giữ định dạng khi lưu và hiện đúng cỡ; ô cỡ chữ của thanh nổi dùng được trong đầu/chân trang; chân trang không còn trống sau khi đổi cỡ chữ; sửa rồi lưu chân trang không còn làm mất kiểu đoạn (`pStyle`) hay thêm khoảng cách `w:after="200"`.
- **Dán và sao chép:** giữ khổ giấy, lề và bảng rộng khi dán vào tài liệu trống; giữ ảnh khi sao chép ngay sau khi chọn bằng bàn phím; hoàn tác trong đầu/chân trang tách riêng khỏi thân văn bản; đánh số section lưu đúng.

### Shell, bảo mật và phụ thuộc

- Thùng rác của Home: hoàn tác thay thế khi hệ điều hành từ chối chuyển tệp gốc vào thùng rác; mục bị thay thế vẫn hiện và nhận ra được trong thùng rác.
- Kiểm tra khung IPC và bỏ qua cấu hình ghi đè renderer ở bản đóng gói; chỉ nạp biến môi trường và di chuyển khoá AI trong hồ sơ của app.
- Cập nhật Electron 43.9.2 và Vite 7.3.8; bỏ phụ thuộc thừa `opentype.js` của `pptx-render`.

### Đóng gói

- Bản cài nhỏ hơn (.dmg macOS arm64 khoảng 171,7 MB, giảm khoảng 12 MB): chỉ giữ gói ngôn ngữ Chromium tiếng Anh và tiếng Việt (giao diện DT Office vẫn đủ 22 thứ tiếng), bỏ tệp `rhwp_bg.wasm` trùng, thay tệp trùng trong `Resources/modules` bằng liên kết.
- Tốn ít RAM hơn: các tệp JavaScript lớn được viết lại bằng mã thoát `\uXXXX` để V8 lưu mã nguồn một byte mỗi ký tự.
- Tiếng giao diện lần đầu mở app lấy từ `app.getPreferredSystemLanguages()` (hàm `langFromSystem`).

### Lưu ý

- Vẫn chỉ kiểm thử trên macOS arm64, ký ad-hoc, chưa notarize (như bản 1.1.0).

## 1.1.0

### Sửa lỗi chức năng & hồi quy

- **Docs (Word):** Khắc phục hồi quy đổi tên alias font (`GenOffice` / `DTOffice`) trong `marks.ts` và `line-metrics.ts`; vá guard `posAtDOM` khi click ngoài node và điều hướng `Tab` qua `gridGap` trong bảng.
- **Docs (Word) — Thao tác bảng kiểu Word:** Hỗ trợ chọn ô, hàng, cột và kéo chọn hình chữ nhật nhiều ô, xóa nhanh bằng `Delete`/`Backspace`, sao chép/cắt/dán định dạng TSV/HTML; bổ sung nút `+` chèn hàng/cột khi di chuột trên viền bảng, mở rộng vùng gộp khi chọn chạm ô đã gộp, tách bước Undo/Redo độc lập cho thao tác bảng và bảo toàn `gridSpan`/`vMerge` khi lưu/mở DOCX.
- **PDF→Word (`pdf2w`):** Cấp quyền tệp khi kéo-thả PDF (`pdf2w:authorize-dropped-pdf`), suy ra `preferredDir` theo `path.dirname` hỗ trợ cả đường dẫn Windows (`\\`), mở PDFium một lần cho cả tài liệu trước khi gọi Gemini Vision, giữ nguyên lệnh LaTeX (`\left`, `\right`, `\text`, `\mathrm`), dùng phông `Cambria Math`, đặt timeout 90 giây cho Gemini Vision và sửa đèn trạng thái AI phản ánh đúng cấu hình khóa.
- **PDF→Word (`pdf2w`) — Hiệu năng & độ ổn định Gemini:** Bổ sung bộ chọn model Gemini cấu hình được, đặt mức suy luận thấp (`thinkingLevel: 'low'`) cho tác vụ đọc trang, giới hạn timeout/retry theo từng trang, thêm bộ đếm thời gian trực tiếp và nút thử lại từng trang lỗi; đồng thời sửa lỗi kẹt lớp phủ `Drop to open` sau khi thả PDF vào tab Chuyển đổi (`pdf2w`), khi `dragleave`, `dragend` hoặc nhấn `Esc` mà không kích hoạt nhầm luồng mở tệp toàn cục.
- **Sheets / Tab / Media / Gemini API:** Guard `target.view` khi tab đang ngủ (`tab-manager.ts`), bọc `try/catch` và giới hạn kích thước đọc cho giao thức `docx-media://`, chuẩn hóa nhận diện lỗi quá tải 503/429 & hủy stream khi retry, và dọn timer 240s khi hủy request (`electron-transport.ts`).
- **Giao diện & i18n:** Rút gọn nhãn phiên bản trong Cài đặt > Giới thiệu (giữ nguyên số phiên bản ở mục Phiên bản, bỏ số phiên bản lặp lại trong dòng "được phát triển bởi" trên toàn bộ 22 ngôn ngữ và bỏ badge trùng ở cột phải); đồng bộ phiên bản CLI `@dtoffice/cli` lên `1.1.0` (khắc phục lệch `0.10.0` trong _Settings → Integrations_), và chỉnh sửa các chuỗi dịch sai nghĩa (`onbNote3`, `setAiByokNote`, `setAiApiProtocolHint`, `Lực Ampe`).

### Gia cố bảo mật

- **Chống command/argument injection:** Thêm `--` và chặn tên tệp bắt đầu bằng `-` khi gọi `osascript`, chỉ kích hoạt nhánh Apple Notes khi đường dẫn nằm trong thư mục Notes hợp lệ.
- **In & xuất PDF/ảnh (Slides & Sheets):** Kiểm tra đường dẫn xuất theo danh sách do hộp thoại cấp, lọc `baseName` chống path traversal, và áp dụng `hardenHiddenPrintWebContents` cùng CSP nghiêm ngặt cho cửa sổ in ẩn.
- **Mã hóa bí mật & che khóa IPC:** Mã hóa khóa trong `auth.json` và `markdown-settings.json` qua `safeStorage` với quyền tệp `0o600` (kèm di chuyển tự động từ bản plaintext cũ) và chỉ trả khóa đã che (`••••1234`) qua IPC về renderer.
- **Kiểm soát truy cập & chống SSRF:** Loại bỏ tự cấp quyền từ renderer ở `files:add`, mở rộng danh sách tệp nhạy cảm bị chặn đính kèm, kiểm tra đường dẫn mở tệp, chặn SSRF khi kết nối S3 tùy chỉnh qua `fetchWithSsrfGuard`, kiểm tra định dạng slug GitHub `owner/repo` và ràng buộc HTTPS cho ảnh từ xa.
- **Ranh giới IPC, CSP & MCP:** Bổ sung `assertTrustedSender` cho các IPC nhạy cảm ở Shell (`home:*`, `integrations:*`, `kb:*`), áp dụng guard cấp quyền session cho 5 ứng dụng độc lập, loại bỏ `ws://localhost:*` khỏi CSP bản production, thu hẹp CORS của giao thức media nội bộ, và kiểm tra `Origin` loopback cũng như `X-Content-Type-Options: nosniff` cho HTTP MCP của CLI.
- **Cập nhật tự động:** Chuyển `update-resume.ts` sang theo dõi redirect thủ công kèm whitelist URL và giới hạn dung lượng tải, bổ sung xác minh chữ ký Ed25519 cho gói Linux AppImage, và vô hiệu hóa updater chưa ký của Docs standalone.

### Giấy phép, đóng gói & tài liệu

- Kiểm tra toàn bộ đồ thị phụ thuộc runtime đóng gói trong `tools/check-licenses.mjs` (bao gồm các gói dùng runtime khai báo ở `devDependencies`), đồng bộ `harfbuzzjs` lên `^1.4.0`, xóa phụ thuộc thừa `officecrypto-tool` khỏi `apps/shell`, xóa tệp rác `apps/shell/release/ziY0K2ye`, cập nhật liên kết sang `dtoffice1921/DT-Office`, đồng bộ trường `author` trên các workspace ứng dụng và bổ sung kiểm tra `win-ocr.exe` trong `beforePack`.

### Lưu ý phát hành & giới hạn đã biết

- **Phạm vi kiểm thử nền tảng:** Bản 1.1.0 mới chỉ được **kiểm thử trên macOS arm64**; **Linux chưa hỗ trợ** (chưa build/kiểm thử `.deb`/AppImage và các cấu hình cộng đồng `packaging/{flatpak,nix,docker}`); **Windows chưa được kiểm chứng** trên hệ điều hành đích.
- **Ký số macOS & tự cập nhật:** Bản build macOS hiện ký **ad-hoc** và **chưa notarize** trên Apple Developer ID; luồng tự cập nhật trên bản macOS ad-hoc sử dụng cơ chế fallback `.zip` có xác minh chữ ký Ed25519 (`.zip.sig`).
- **Khóa xác minh cập nhật tự động:** Đã nhúng khóa công khai Ed25519 vào `UPDATE_PUBLIC_KEYS` tại `apps/shell/src/shared/update-signing.ts`; khi đóng gói phát hành cần cung cấp khóa bí mật tương ứng qua `UPDATE_SIGNING_KEY_PATH` hoặc `UPDATE_SIGNING_KEY` để ký và xác minh `.sig`.

## 1.0.9

- Chuyển liên kết repository GitHub và API đếm sao sang `dtoffice1921/DT-Office`.
- Báo cáo đầy đủ trường hợp khóa `fileSearch.jevKeys` không giải mã được trong `unreadableSecrets` cùng kiểm thử tương ứng.
- Ghi công DT Office và liệt kê các thay đổi ở đầu tệp `NOTICE` (giữ nguyên toàn bộ `NOTICE` gốc của GenOffice / Mainfunc, Inc.), bổ sung `LICENSE`, `NOTICE` và `LICENSE-UNICODE.txt` vào `extraResources` của bản đóng gói, và hiển thị dòng ghi công GenOffice trong hộp thoại About.
- Cập nhật trường `author`, `NSHumanReadableCopyright` và siêu dữ liệu gói Linux / Flatpak (`Van Loi Nguyen <dtoffice1921@gmail.com>`, `io.github.dtoffice1921`, `dtoffice1921/DT-Office`).
- Gỡ nút và kênh `genoffice.ai/join`, đổi URL thăm dò proxy hệ thống (`resolveProxy`) sang `https://github.com/`, và cập nhật thông báo `aiCreditsExhausted` trên mọi ngôn ngữ.

## 1.0.8

- Đồng bộ tên sản phẩm thành **DTOffice**, lệnh thao tác tài liệu thành `dtoffice` và tên các gói nội bộ thành `@dtoffice/*`.
- Hồ sơ mới ưu tiên Codex CLI cho chat AI. DTOffice dùng phiên đăng nhập Codex hiện có và giữ lựa chọn nhà cung cấp của hồ sơ cũ.
- Bản đóng gói bỏ Genspark CLI. Các nhà cung cấp tìm kiếm và media độc lập vẫn hoạt động.
- Giữ định danh cài đặt và cập nhật, tên dịch vụ Keychain, đường đọc hồ sơ cũ và bí danh cho CLI, biến môi trường và MCP. Xem [ghi chú tương thích khi nâng cấp](docs/dtoffice-compatibility.md).
- Cập nhật `node-forge` lên `1.4.4` cho tính năng ký PDF.

## 1.0.7

Tài liệu này tổng hợp các thay đổi từ commit gốc `ce0da89` đến nhánh `fix/phase5.5` (Chuỗi khắc phục & gia cố bảo mật Giai đoạn 1 → 5.5).

---

## Thay đổi gây lỗi (Breaking Changes)

1. **MCP Server yêu cầu Bearer token bắt buộc (`apps/shell/src/main/mcp/`)**
   - Các tuyến `/mcp`, `/sse`, `/messages` đều yêu cầu header `Authorization: Bearer <token>` (kiểm tra constant-time qua `verifyBearerToken`).
   - Token hex 256-bit được tự sinh và lưu trong `<userData>/mcp-token` với quyền `0o600`. Các client MCP cũ không gửi Bearer token sẽ nhận `401 Unauthorized`.

2. **Khóa API được mã hóa bằng `safeStorage` (`packages/ai-provider/src/secret-store.ts`)**
   - Khi khởi động (`app.whenReady()`), khóa plaintext trong `ai-settings.json`, `app-settings.json`, `~/.pdf2word_config.json`, và `.env` được di chuyển sang định dạng `enc:v1:<base64>` thông qua cipher tiêm từ tiến trình `main` (`registerSecretCipher`) và cấp quyền file `0o600`.
   - CLI (`@dtoffice/cli`) chạy độc lập ngoài Electron sẽ hướng dẫn đặt biến môi trường `GEMINI_API_KEY` hoặc chạy qua app DTOffice khi gặp khóa `enc:v1:...` mà không phá khóa trên đĩa.

3. **Các dịch vụ HTTP cục bộ chỉ lắng nghe loopback (`127.0.0.1`)**
   - MCP server và capture server nội bộ chỉ bind `127.0.0.1` và kiểm tra xác thực/quyền truy cập cục bộ; các kết nối từ địa chỉ ngoài máy hoặc không có xác thực bị từ chối.

4. **Chế độ Print / Export PDF chặn script + network và dùng DOM snapshot cho Preview**
   - `hidden-print-guard.ts` gắn CSP không cho phép `<script>` trong cửa sổ in/export ẩn và chặn request mạng không hợp lệ (chỉ cho phép tài nguyên nội bộ hoặc `https:` công khai an toàn khi được bật cấu hình).
   - Luồng xuất HTML/Preview chụp DOM snapshot tĩnh đã làm sạch (`snapshot-sanitize.ts`, `PreviewFrame.tsx`, `inspector.js` trong Isolated World dùng `MessagePort` xác thực bằng token riêng từng view) thay vì thực thi script trang không tin cậy khi xuất PDF/in.

5. **Xác thực bản cập nhật bằng khóa công khai Ed25519 nhúng sẵn (TOFU từ bản phát hành có chữ ký đầu tiên)**
   - Cả macOS (`.zip`) và Windows (NSIS `.exe`) đều yêu cầu file manifest `.sig` JSON (tối đa 4 KiB, trường `v: 1`, `platform`, `version`, `file`, `size`, `sha512`, `signature` ký với tiền tố `dt-office-update/v1\n`) kiểm tra bằng `UPDATE_PUBLIC_KEYS` (`apps/shell/src/shared/update-signing.ts`).
   - Các bản chưa cấu hình khóa công khai trong `UPDATE_PUBLIC_KEYS` hoặc thiếu/hỏng `.sig` sẽ **fail-closed** và từ chối cài đặt. (Khuyến nghị nhúng cả khóa chính lẫn khóa dự phòng offline ngay từ bản phát hành có chữ ký đầu tiên.)

6. **Tắt tự động cài khi thoát trên Windows trước khi xác minh (`autoInstallOnAppQuit`)**
   - Trên Windows, `autoUpdater.autoInstallOnAppQuit` được tắt để tránh cài đặt âm thầm trước khi bước kiểm chữ ký Ed25519 `.sig` hoàn tất; nút khởi động lại/cài đặt trên UI cập nhật chỉ mở sau khi xác minh thành công và kiểm tra lại tệp trên đĩa ngay trước khi cài.

---

## Bảo mật (Security)

- **Cập nhật tự động (Auto-Updater):**
  - Hợp nhất logic xác minh Ed25519 manifest `.sig` cho cả macOS & Windows tại `apps/shell/src/shared/update-signing.ts` (chuẩn hóa version không tiền tố `v`, kiểm tra chống hạ cấp version, phân giải URL `.sig` kể cả tên asset có khoảng trắng/`%20`/dấu chấm của GitHub, chặn injection `testHooks`/env khi `app.isPackaged`).
  - Bảo vệ đường dẫn `updater.ts` trước khi gọi `quitAndInstall`: xác minh lại artifact + `.sig` trên đĩa, không đặt `publisherName` giả cho bộ cài chưa ký Authenticode.
- **Bảo vệ bí mật & IPC khởi động:**
  - Tách hoàn toàn phụ thuộc `electron` khỏi `@dtoffice/ai-provider` bằng cơ chế `registerSecretCipher(...)` để CLI chạy sạch trong Node thuần.
  - Chống mất khóa `enc:v1:...` khi giải mã lỗi (`prepareAiSettingsForSave`, `prepareKeyRecordForSave`, `writeProtectedAiSettingsFile`) ở Docs, Sheets, Slides, Shell, PDF, Markdown, HTML và hiện thông báo khóa không đọc được trên Settings UI thay vì ghi rỗng đè khóa.
  - Đảm bảo thứ tự khởi động trên cả 7 ứng dụng (`shell`, `docs`, `sheets`, `slides`, `pdf`, `markdown`, `html`): `registerSecretCipher` và mọi `ipcMain.handle` liên quan AI key được đăng ký trước khi tạo `BrowserWindow`/`WebContentsView` hoặc gọi `loadURL`, không có `await` chen giữa.
  - Kiểm tra bundle renderer đầu ra (`scripts/check-renderer-bundles.mjs`) bảo đảm 0 tham chiếu `secret-store`, `node:fs`, `keytar`, `safeStorage`, `enc:v1:`.
- **Cô lập HTML Preview, Print, File System & Starred Files:**
  - Cô lập `inspector.js` trong Isolated World + xác thực `MessagePort` hai lớp trong `PreviewFrame.tsx`; lọc CSS `@import`, `on*` event handler và URL scheme nguy hiểm qua `snapshot-sanitize.ts`.
  - Siết guard cho chèn ảnh cục bộ ở Sheets (`local-image-guard.ts`: magic bytes + path an toàn) và đánh dấu sao tệp trong Shell (`star-guard.ts`: chống symlink thoát vùng/đọc file nhạy cảm).

---

## Độ tin cậy / Bug (Reliability & Bug Fixes)

- Sửa lỗi biên dịch `@dtoffice/cli` do `secret-store.ts` từng kéo `electron` vào gói CLI (Giai đoạn 5.3).
- Sửa thứ tự khởi tạo cửa sổ/view ở Sheets (`createSheetsWindow`, `createSheetsView`) để `registerSheetsAiIpc()` luôn gắn trước `new BrowserWindow` / `new WebContentsView`.
- Bổ sung handler `ai:get-settings` / `ai:set-settings` dùng `getResolvedAiSettingsFromFile` + `saveSanitizedAiSettingsToFile` cho chế độ chạy độc lập của PDF, Markdown và HTML.
- Chuẩn hóa xử lý version không tiền tố `v` giữa feed cập nhật, `sign-update.mjs`, `release-signing-guard.mjs` và verifier.
- Khắc phục các lỗi được phát hiện ở Giai đoạn 3 / 3.1 / 3.2 (hỗ trợ resume tải cập nhật, đồng bộ trạng thái UI updater, kiểm soát lỗi giải mã khóa).

---

## Dung lượng (Bundle & Artifact Size)

- Lược bớt bản build thừa khi đóng gói desktop trong `apps/shell/electron-builder.cjs`: chỉ đóng gói `preload` và `renderer/` thay vì toàn bộ `out/main` của 6 module con vào `extraResources`.
- Cắt mỏng binary macOS `xlsx-sidecar` theo kiến trúc `arm64` đơn khi build arm64-only (`afterPack`) và ký lại ad-hoc trước bước kiểm định.
- Lọc tệp phi runtime khỏi `cli/node_modules` trong `packages/cli/collect-deps.mjs`.
- Cắt giảm danh sách `electronLanguages` không cần thiết trong cấu hình đóng gói Shell.
- Loại bỏ khối `"build"` và script `dist:*` cũ mồ côi khỏi `apps/docs/package.json` và `apps/slides/package.json`.

---

## Build & Quy trình phát hành (Build & Release Pipeline)

- Bổ sung cổng kiểm tra đóng gói tự động `scripts/release-verify.mjs` (cho cả macOS `.app`/`.zip`/`.dmg` và Windows unpacked/NSIS `.exe`) + tích hợp vào `afterAllArtifactBuild` và `scripts/run-release-builder.mjs`.
- Bổ sung script khóa phát hành & công cụ ký `scripts/gen-update-key.mjs`, `scripts/sign-update.mjs`, `scripts/release-signing-guard.mjs`, smoke-test gói CLI `scripts/smoke-cli-dist.mjs`, và công cụ kiểm tra đồng bộ phiên bản workspace `tools/check-workspace-tooling-versions.mjs`.
- Đưa `.env.example` sạch (chỉ chứa placeholder) vào kho mã nguồn.

---

## Script thử tay trước phát hành (Manual Smoke Script)

Thực hiện tuần tự trên bản đóng gói (`dist:mac` / `dist:win`) trước khi gắn thẻ phát hành:

1. **Mở từng tab trong Shell:** Mở lần lượt **Docs**, **Sheets**, **Slides**, **PDF**, **Markdown**, **HTML**; xác nhận mỗi tab tải UI đầy đủ, không báo `No handler registered` và tách/nhập cửa sổ hoạt động bình thường.
2. **Nhập khóa / đổi cài đặt / mở lại:** Vào _Settings → AI_, nhập API key, lưu; thay đổi một tùy chọn khác (ví dụ _Max Output Tokens_ / _Model_), tắt hẳn app rồi mở lại -> xác nhận `ai-settings.json` có tiền tố `enc:v1:` với quyền `0o600` và không mất khóa khi lưu cài đặt khác (nếu giả lập lỗi giải mã, UI báo _"Khóa không đọc được, hãy nhập lại"_ và giữ nguyên `enc:v1:` cũ).
3. **Sheets tính lại:** Mở workbook `.xlsx`, sửa giá trị ô đầu vào và công thức (`=SUM(...)`), xác nhận `xlsx-sidecar` cập nhật lại giá trị hiển thị và lưu thành công.
4. **HWP:** Mở/chuyển đổi một tệp `.hwp` hoặc `.hwpx` sang Docs, kiểm tra nội dung và định dạng hiển thị đầy đủ.
5. **Xuất PDF HTML:** Mở tệp HTML có thẻ `<script>` / `@import` hoặc ảnh, chuyển sang Preview rồi **Export PDF** -> xác nhận PDF xuất ra từ DOM snapshot sạch, không thực thi `<script>` hay gọi mạng ngoài ý muốn.
6. **Micro Slides:** Mở tab Slides, kích hoạt ghi âm/thuyết trình dùng micro -> xác nhận hộp thoại cấp quyền micro của session guard hoạt động và thu được tín hiệu âm thanh.
7. **MCP token:** Bật MCP server trong _Settings_, thử `curl http://127.0.0.1:3093/mcp` không có header -> nhận `401`; đọc token tại `<userData>/mcp-token` gửi `Authorization: Bearer <token>` -> gọi `initialize` / `tools/list` thành công.
8. **CLI:** Chạy `dtoffice` CLI (chuyển đổi/đọc `.docx`/`.xlsx`), kiểm tra lệnh dùng AI khi thiếu `GEMINI_API_KEY` hiện gợi ý rõ ràng thay vì crash hay ghi đè khóa `enc:v1:` của desktop.
9. **Cập nhật ad-hoc A → B:** Chạy bản A (`1.0.x`) ký ad-hoc + khóa công khai Ed25519 thử nghiệm, trỏ feed tới bản B (`1.0.y`) kèm `.sig`; kiểm tra Windows giữ `autoInstallOnAppQuit = false`, nút khởi động lại khóa trong khi kiểm `.sig`, xác minh `.sig` thành công rồi khởi động lại lên bản B.

---

## Bảng ghi số đo (Metrics Log)

| Hạng mục đo                               | Nền tảng / Cấu hình                    | Giá trị baseline | Giá trị đo thực tế                                                                                                 | Ghi chú                                                       |
| ----------------------------------------- | -------------------------------------- | ---------------- | ------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------- |
| Kích thước `.dmg` / `.zip` / `.exe`       | macOS arm64 (`.dmg`, `.zip`) / Win x64 |                  | `DTOffice-1.1.0-arm64.dmg`: 185,284,648 B (~176.7 MiB); `DTOffice-1.1.0-arm64-mac.zip`: 185,349,012 B (~176.8 MiB) | Build v1.1.0 ký ad-hoc, chưa notarize; Windows `.exe` chưa đo |
| Thời gian khởi động (launch → Home ready) | Cold start (ms)                        |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
| RAM — Tab Home (mặc định)                 | Process total / renderer (MB)          |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
| RAM — Tab Docs                            | +1 tab `.docx` (MB)                    |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
| RAM — Tab Sheets                          | +1 tab `.xlsx` + `xlsx-sidecar` (MB)   |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
| RAM — Tab Slides                          | +1 tab `.pptx` (MB)                    |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
| RAM — Tab PDF                             | +1 tab `.pdf` (MB)                     |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
| RAM — Tab Markdown                        | +1 tab `.md` (MB)                      |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
| RAM — Tab HTML                            | +1 tab `.html` + preview (MB)          |                  | Chưa đo trong lần build v1.1.0 headless này                                                                        |                                                               |
