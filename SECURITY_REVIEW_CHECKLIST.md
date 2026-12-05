# Security Review Checklist

Danh sách các tệp nhạy cảm về bảo mật đã được sửa đổi hoặc tạo mới từ commit gốc `ce0da89` đến `HEAD` (`fix/phase5.5`), kèm trọng tâm kiểm tra và lệnh `git diff` trực tiếp cho người đánh giá.

---

## 1. Quản lý bí mật & mã hóa khóa API

- **`packages/ai-provider/src/secret-store.ts`**
  - *Trọng tâm kiểm tra:* Không phụ thuộc `electron`; cơ chế `registerSecretCipher`; `prepareAiSettingsForSave` / `prepareKeyRecordForSave` giữ nguyên `enc:v1:...` khi giải mã lỗi; quyền file `0o600`; di chuyển plaintext an toàn kèm kiểm tra round-trip trước khi xóa bản gốc.
  - ```bash
    git diff ce0da89..HEAD -- packages/ai-provider/src/secret-store.ts
    ```

## 2. Xác thực cập nhật tự động (Auto-Update Signing & Enforcement)

- **`apps/shell/src/shared/update-signing.ts`**
  - *Trọng tâm kiểm tra:* Định dạng manifest `.sig` JSON `v: 1` (giới hạn 4 KiB, từ chối trường lạ/thiếu/sai kiểu), chuỗi ký phân tách miền `dt-office-update/v1\n`, chuẩn hóa & kiểm tra chống hạ cấp version, phân giải URL `.sig`, fail-closed khi `UPDATE_PUBLIC_KEYS` rỗng, chặn `testHooks` khi `app.isPackaged`.
  - ```bash
    git diff ce0da89..HEAD -- apps/shell/src/shared/update-signing.ts
    ```

- **`apps/shell/src/main/mac-zip-updater.ts`**
  - *Trọng tâm kiểm tra:* Re-export hằng số/hàm xác thực; xác minh tải `.zip` macOS trước khi giải nén/cài đặt và giới hạn kích thước archive.
  - ```bash
    git diff ce0da89..HEAD -- apps/shell/src/main/mac-zip-updater.ts
    ```

- **`apps/shell/src/main/updater.ts`**
  - *Trọng tâm kiểm tra:* Lớp enforcement chính trên Windows/macOS; tắt `autoInstallOnAppQuit` cho tới khi kiểm `.sig` xong; khóa nút "Khởi động lại để cập nhật" trên UI trong lúc xác minh/khi lỗi; xác minh lại artifact + `.sig` trên đĩa trước `quitAndInstall`.
  - ```bash
    git diff ce0da89..HEAD -- apps/shell/src/main/updater.ts
    ```

## 3. Xác thực MCP Server & Loopback

- **`apps/shell/src/main/mcp/mcp-auth.ts`**
  - *Trọng tâm kiểm tra:* Tạo token ngẫu nhiên 256-bit lưu `0o600` và so sánh hằng thời gian (`timingSafeEqual`) trong `verifyBearerToken`.
  - ```bash
    git diff ce0da89..HEAD -- apps/shell/src/main/mcp/mcp-auth.ts
    ```

- **`apps/shell/src/main/mcp/mcp-server.ts`**
  - *Trọng tâm kiểm tra:* Chỉ lắng nghe loopback `127.0.0.1`; áp dụng Bearer auth trên cả Streamable HTTP (`/mcp`) và SSE (`/sse`, `/messages`).
  - ```bash
    git diff ce0da89..HEAD -- apps/shell/src/main/mcp/mcp-server.ts
    ```

## 4. Cô lập HTML Preview, Snapshot & In/PDF

- **`apps/html/src/renderer/preview/PreviewFrame.tsx`**
  - *Trọng tâm kiểm tra:* Trao đổi `MessagePort` xác thực bằng token riêng mỗi view; bỏ qua `window.postMessage` từ script trang không tin cậy sau khi thiết lập port.
  - ```bash
    git diff ce0da89..HEAD -- apps/html/src/renderer/preview/PreviewFrame.tsx
    ```

- **`apps/html/src/renderer/preview/inspector.js`**
  - *Trọng tâm kiểm tra:* Chạy trong Electron Isolated World; không đọc/nhận dữ liệu tin cậy khi thiếu token/port hợp lệ; chụp DOM snapshot an toàn.
  - ```bash
    git diff ce0da89..HEAD -- apps/html/src/renderer/preview/inspector.js
    ```

- **`apps/html/src/shared/snapshot-sanitize.ts`**
  - *Trọng tâm kiểm tra:* Loại bỏ thuộc tính `on*`, `@import` CSS và các URI scheme nguy hiểm (`javascript:`, `vbscript:`, `data:text/html`) ở cả main & renderer.
  - ```bash
    git diff ce0da89..HEAD -- apps/html/src/shared/snapshot-sanitize.ts
    ```

- **`packages/electron-utils/src/hidden-print-guard.ts`**
  - *Trọng tâm kiểm tra:* Áp dụng CSP chặn script cho cửa sổ ẩn in/PDF và kiểm soát chặt request mạng / redirect / file nội bộ.
  - ```bash
    git diff ce0da89..HEAD -- packages/electron-utils/src/hidden-print-guard.ts
    ```

## 5. Bảo vệ truy cập tệp cục bộ

- **`apps/sheets/src/main/local-image-guard.ts`**
  - *Trọng tâm kiểm tra:* Xác thực phần mở rộng ảnh, magic bytes (PNG/JPEG/GIF), giới hạn kích thước (`MAX_LOCAL_IMAGE_BYTES`) và chặn đường dẫn nhạy cảm trước khi nhúng ảnh từ đĩa.
  - ```bash
    git diff ce0da89..HEAD -- apps/sheets/src/main/local-image-guard.ts
    ```

- **`apps/shell/src/main/star-guard.ts`**
  - *Trọng tâm kiểm tra:* Giải phân giải symlink bằng `realpathSync`, xác minh tệp nằm trong nguồn hiển thị với người dùng và đi qua `isSafeAttachmentPath` trước khi lưu `starred.json`.
  - ```bash
    git diff ce0da89..HEAD -- apps/shell/src/main/star-guard.ts
    ```

## 6. Cổng phát hành, đóng gói & khởi động IPC

- **`scripts/release-verify.mjs` & `scripts/release-signing-guard.mjs` & `scripts/sign-update.mjs`**
  - *Trọng tâm kiểm tra:* Fail-closed khi thiếu khóa ký hoặc thiếu thành phần gói (`xlsx-sidecar`, `modules/`, `.sig`, `lipo -archs`, `codesign --verify`).
  - ```bash
    git diff ce0da89..HEAD -- scripts/release-verify.mjs scripts/release-signing-guard.mjs scripts/sign-update.mjs
    ```

- **`apps/shell/electron-builder.cjs` & `apps/shell/src/main/index.ts`**
  - *Trọng tâm kiểm tra:* Thứ tự `registerSecretCipher` -> di chuyển bí mật -> đăng ký IPC trước `createShellWindow()`, lược bớt `extraResources`, thinning + ad-hoc signing macOS.
  - ```bash
    git diff ce0da89..HEAD -- apps/shell/electron-builder.cjs apps/shell/src/main/index.ts
    ```
