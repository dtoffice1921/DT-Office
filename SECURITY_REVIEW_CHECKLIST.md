# Security Review Checklist

Danh sách các tệp nhạy cảm về bảo mật đã được sửa đổi hoặc tạo mới từ commit gốc `ce0da89` đến `HEAD`, kèm trọng tâm kiểm tra và lệnh `git diff` trực tiếp cho người đánh giá.

## 1. Quản lý bí mật & mã hóa khóa API

### `packages/ai-provider/src/secret-store.ts`

- Trọng tâm kiểm tra: không phụ thuộc `electron`, cơ chế `registerSecretCipher`, giữ nguyên `enc:v1:...` khi giải mã lỗi (`prepareAiSettingsForSave`, `prepareKeyRecordForSave`, `writeProtectedAiSettingsFile`), quyền file `0o600`, và kiểm tra round-trip trước khi xóa plaintext.

```bash
git diff ce0da89..HEAD -- packages/ai-provider/src/secret-store.ts
```

## 2. Xác thực cập nhật tự động (Auto-Update Signing & Enforcement)

### `apps/shell/src/shared/update-signing.ts`

- Trọng tâm kiểm tra: định dạng manifest `.sig` JSON `v: 1` (tối đa 4 KiB, từ chối trường lạ/thiếu/sai kiểu), chuỗi ký `dt-office-update/v1\n`, chuẩn hóa & chống hạ cấp version, phân giải URL `.sig`, fail-closed khi `UPDATE_PUBLIC_KEYS` rỗng, chặn `testHooks` khi `app.isPackaged`.

```bash
git diff ce0da89..HEAD -- apps/shell/src/shared/update-signing.ts
```

### `apps/shell/src/main/mac-zip-updater.ts`

- Trọng tâm kiểm tra: re-export hằng số/hàm xác thực, kiểm chữ ký tải `.zip` macOS trước khi giải nén/cài đặt và giới hạn kích thước archive.

```bash
git diff ce0da89..HEAD -- apps/shell/src/main/mac-zip-updater.ts
```

### `apps/shell/src/main/updater.ts`

- Trọng tâm kiểm tra: lớp enforcement chính trên Windows/macOS, tắt `autoInstallOnAppQuit` cho tới khi kiểm `.sig` xong, khóa nút khởi động lại khi đang xác minh/lỗi, xác minh lại artifact + `.sig` trên đĩa trước `quitAndInstall`.

```bash
git diff ce0da89..HEAD -- apps/shell/src/main/updater.ts
```

## 3. Xác thực MCP Server & Loopback

### `apps/shell/src/main/mcp/mcp-auth.ts`

- Trọng tâm kiểm tra: tạo token ngẫu nhiên 256-bit lưu `0o600` và so sánh hằng thời gian (`timingSafeEqual`) trong `verifyBearerToken`.

```bash
git diff ce0da89..HEAD -- apps/shell/src/main/mcp/mcp-auth.ts
```

### `apps/shell/src/main/mcp/mcp-server.ts`

- Trọng tâm kiểm tra: chỉ lắng nghe loopback `127.0.0.1`, áp dụng Bearer auth trên cả Streamable HTTP (`/mcp`) và SSE (`/sse`, `/messages`).

```bash
git diff ce0da89..HEAD -- apps/shell/src/main/mcp/mcp-server.ts
```

## 4. Cô lập HTML Preview, Snapshot & In/PDF

### `apps/html/src/renderer/preview/PreviewFrame.tsx`

- Trọng tâm kiểm tra: trao đổi `MessagePort` xác thực bằng token riêng mỗi view, bỏ qua `window.postMessage` từ script trang không tin cậy sau khi thiết lập port.

```bash
git diff ce0da89..HEAD -- apps/html/src/renderer/preview/PreviewFrame.tsx
```

### `apps/html/src/renderer/preview/inspector.js`

- Trọng tâm kiểm tra: chạy trong Electron Isolated World, từ chối thông điệp thiếu token/port hợp lệ, chụp DOM snapshot an toàn.

```bash
git diff ce0da89..HEAD -- apps/html/src/renderer/preview/inspector.js
```

### `apps/html/src/shared/snapshot-sanitize.ts`

- Trọng tâm kiểm tra: loại bỏ thuộc tính `on*`, `@import` CSS và URL scheme nguy hiểm (`javascript:`, `vbscript:`, `data:text/html`).

```bash
git diff ce0da89..HEAD -- apps/html/src/shared/snapshot-sanitize.ts
```

### `packages/electron-utils/src/hidden-print-guard.ts`

- Trọng tâm kiểm tra: áp dụng CSP chặn script cho cửa sổ ẩn in/PDF và kiểm soát chặt request mạng / redirect / file nội bộ.

```bash
git diff ce0da89..HEAD -- packages/electron-utils/src/hidden-print-guard.ts
```

## 5. Bảo vệ truy cập tệp cục bộ

### `apps/sheets/src/main/local-image-guard.ts`

- Trọng tâm kiểm tra: kiểm tra phần mở rộng ảnh, magic bytes (PNG/JPEG/GIF), giới hạn kích thước (`MAX_LOCAL_IMAGE_BYTES`) và chặn đường dẫn nhạy cảm.

```bash
git diff ce0da89..HEAD -- apps/sheets/src/main/local-image-guard.ts
```

### `apps/shell/src/main/star-guard.ts`

- Trọng tâm kiểm tra: giải phân giải symlink bằng `realpathSync`, xác minh tệp nằm trong nguồn hiển thị với người dùng và đi qua `isSafeAttachmentPath`.

```bash
git diff ce0da89..HEAD -- apps/shell/src/main/star-guard.ts
```

## 6. Cổng phát hành, đóng gói & khởi động IPC

### `scripts/release-verify.mjs` & `scripts/release-signing-guard.mjs` & `scripts/sign-update.mjs`

- Trọng tâm kiểm tra: fail-closed khi thiếu khóa ký hoặc thiếu thành phần gói (`xlsx-sidecar`, `modules/`, `.sig`, `lipo -archs`, `codesign --verify`).

```bash
git diff ce0da89..HEAD -- scripts/release-verify.mjs scripts/release-signing-guard.mjs scripts/sign-update.mjs
```

### `apps/shell/electron-builder.cjs` & `apps/shell/src/main/index.ts`

- Trọng tâm kiểm tra: thứ tự `registerSecretCipher` → di chuyển bí mật → đăng ký IPC trước `createShellWindow()`, lược bớt `extraResources`, thinning + ad-hoc signing macOS.

```bash
git diff ce0da89..HEAD -- apps/shell/electron-builder.cjs apps/shell/src/main/index.ts
```
