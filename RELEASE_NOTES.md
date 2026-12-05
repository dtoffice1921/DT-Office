# Ghi chú phát hành — DT Office (`1.0.7`)

Tài liệu này tổng hợp các thay đổi từ commit gốc `ce0da89` đến nhánh `fix/phase5.5` (Chuỗi khắc phục & gia cố bảo mật Giai đoạn 1 → 5.5).

---

## Thay đổi gây lỗi (Breaking Changes)

1. **MCP Server yêu cầu Bearer token bắt buộc (`apps/shell/src/main/mcp/`)**
   - Các tuyến `/mcp`, `/sse`, `/messages` đều yêu cầu header `Authorization: Bearer <token>` (kiểm tra constant-time qua `verifyBearerToken`).
   - Token hex 256-bit được tự sinh và lưu trong `<userData>/mcp-token` với quyền `0o600`. Các client MCP cũ không gửi Bearer token sẽ nhận `401 Unauthorized`.

2. **Khóa API được mã hóa bằng `safeStorage` (`packages/ai-provider/src/secret-store.ts`)**
   - Khi khởi động (`app.whenReady()`), khóa plaintext trong `ai-settings.json`, `app-settings.json`, `~/.pdf2word_config.json`, và `.env` được di chuyển sang định dạng `enc:v1:<base64>` thông qua cipher tiêm từ tiến trình `main` (`registerSecretCipher`) và cấp quyền file `0o600`.
   - CLI (`@genoffice/cli`) chạy độc lập ngoài Electron sẽ hướng dẫn đặt biến môi trường `GEMINI_API_KEY` hoặc chạy qua app DT Office khi gặp khóa `enc:v1:...` mà không phá khóa trên đĩa.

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
  - Tách hoàn toàn phụ thuộc `electron` khỏi `@genoffice/ai-provider` bằng cơ chế `registerSecretCipher(...)` để CLI chạy sạch trong Node thuần.
  - Chống mất khóa `enc:v1:...` khi giải mã lỗi (`prepareAiSettingsForSave`, `prepareKeyRecordForSave`, `writeProtectedAiSettingsFile`) ở Docs, Sheets, Slides, Shell, PDF, Markdown, HTML và hiện thông báo khóa không đọc được trên Settings UI thay vì ghi rỗng đè khóa.
  - Đảm bảo thứ tự khởi động trên cả 7 ứng dụng (`shell`, `docs`, `sheets`, `slides`, `pdf`, `markdown`, `html`): `registerSecretCipher` và mọi `ipcMain.handle` liên quan AI key được đăng ký trước khi tạo `BrowserWindow`/`WebContentsView` hoặc gọi `loadURL`, không có `await` chen giữa.
  - Kiểm tra bundle renderer đầu ra (`scripts/check-renderer-bundles.mjs`) bảo đảm 0 tham chiếu `secret-store`, `node:fs`, `keytar`, `safeStorage`, `enc:v1:`.
- **Cô lập HTML Preview, Print, File System & Starred Files:**
  - Cô lập `inspector.js` trong Isolated World + xác thực `MessagePort` hai lớp trong `PreviewFrame.tsx`; lọc CSS `@import`, `on*` event handler và URL scheme nguy hiểm qua `snapshot-sanitize.ts`.
  - Siết guard cho chèn ảnh cục bộ ở Sheets (`local-image-guard.ts`: magic bytes + path an toàn) và đánh dấu sao tệp trong Shell (`star-guard.ts`: chống symlink thoát vùng/đọc file nhạy cảm).

---

## Độ tin cậy / Bug (Reliability & Bug Fixes)

- Sửa lỗi biên dịch `@genoffice/cli` do `secret-store.ts` từng kéo `electron` vào gói CLI (Giai đoạn 5.3).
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
