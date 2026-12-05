# Signing Auto-Updates (Ed25519 Detached Signatures & Platform Code Signing)

DT Office verifies downloaded update artifacts on both **macOS (`.zip` fallback)** and **Windows (NSIS `.exe`)** using **detached Ed25519 signatures (`.sig`)** checked against the hardcoded SPKI public key list **`UPDATE_PUBLIC_KEYS`** in [`apps/shell/src/shared/update-signing.ts`](../apps/shell/src/shared/update-signing.ts) (re-exported by [`apps/shell/src/main/mac-zip-updater.ts`](../apps/shell/src/main/mac-zip-updater.ts)).

Until a valid public key is embedded in `UPDATE_PUBLIC_KEYS`, update verification fails closed and refuses installation.

---

## 1. Generate Signing Keypairs (Primary + Offline Backup)

Generate **two** independent Ed25519 keypairs **outside the repository** before the very first signed release (`gen-update-key.mjs` refuses paths inside the repo and writes each private key with `0600` permissions):

```bash
node scripts/gen-update-key.mjs --out ~/.secrets/dt-office-update-primary.pem
node scripts/gen-update-key.mjs --out ~/.secrets/dt-office-update-backup.pem
```

1. Use `~/.secrets/dt-office-update-primary.pem` for routine CI/release signing (`UPDATE_SIGNING_KEY` or `UPDATE_SIGNING_KEY_PATH`). Store `~/.secrets/dt-office-update-backup.pem` strictly **offline** (air-gapped vault / hardware-encrypted backup). **Never commit either private key.**
2. Embed **both** `BEGIN PUBLIC KEY ... END PUBLIC KEY` outputs inside `UPDATE_PUBLIC_KEYS` in [`apps/shell/src/shared/update-signing.ts`](../apps/shell/src/shared/update-signing.ts) starting from the first signed release: `[PRIMARY_PUBLIC_KEY, BACKUP_PUBLIC_KEY]`. Having an offline backup key pre-trusted in deployed clients avoids bricking auto-update if the primary signing key is ever lost or revoked.

---

## 2. Sign macOS (`.zip`) & Windows (`.exe`) Releases

### Automated via Release Wrapper (`scripts/run-release-builder.mjs`)

Export either `UPDATE_SIGNING_KEY_PATH` (file path) or `UPDATE_SIGNING_KEY` (PEM string) before running a release build:

```bash
export UPDATE_SIGNING_KEY_PATH=~/.secrets/dt-office-update-ed25519.pem
npm run release -w @genoffice/shell        # macOS
npm run release:win -w @genoffice/shell    # Windows
```

`run-release-builder.mjs` + `release-signing-guard.mjs` block publishing `--mac` or `--win` releases when `UPDATE_SIGNING_KEY_PATH`/`UPDATE_SIGNING_KEY` is missing, when `UPDATE_PUBLIC_KEYS` is empty, or when the private signing key's derived public key does not match `UPDATE_PUBLIC_KEYS`. Release builds also set `GENOFFICE_REQUIRE_NATIVE=1` so a missing `cargo` / Rust `xlsx-sidecar` binary fails the release rather than silently shipping without it.

In `afterAllArtifactBuild` ([`apps/shell/build/notarize-dmg.js`](../apps/shell/build/notarize-dmg.js)), after packaging and any platform code-signing completes, every `.zip` and `.exe` artifact is signed with `scripts/sign-update.mjs` (`--version`, `--platform`) and immediately re-verified using the app's own `verifySignedUpdateArtifact` + exact filename check before `electron-builder` uploads both `<artifact>` and `<artifact>.sig` to GitHub Releases.

### Signed `.sig` Manifest Format (`v: 1`)

Each `.sig` file is UTF-8 JSON (max `4 KiB`) containing:

```json
{
  "v": 1,
  "platform": "win32",
  "version": "1.0.8",
  "file": "DT Office Setup 1.0.8.exe",
  "size": 123456789,
  "sha512": "<base64 SHA-512>",
  "signature": "<base64 Ed25519>"
}
```

Instead of signing raw JSON formatting, both `sign-update.mjs` and the verifier reconstruct the exact domain-separated UTF-8 signing string from the parsed fields:

```text
dt-office-update/v1\n<platform>\n<version>\n<file>\n<size>\n<sha512>
```

The verifier validates strict schema/types (rejecting unknown `v`, missing or extra fields), verifies the Ed25519 signature over the canonical string, confirms runtime `platform`, artifact basename `file`, exact byte `size`, streaming SHA-512 (`createReadStream`, O(1) memory), that signed `manifest.version` matches the feed's `expectedVersion`, and that signed `manifest.version` is strictly newer than the running `currentVersion`.

### Manual Signing (`scripts/sign-update.mjs`)

```bash
node scripts/sign-update.mjs \
  --file "apps/shell/release/DT Office Setup 1.0.8.exe" \
  --version 1.0.8 \
  --platform win32 \
  --key ~/.secrets/dt-office-update-ed25519.pem
```

Upload both the installer (`.zip` / `.exe`) and its matching `.sig` to GitHub Releases over HTTPS (`github.com` / `objects.githubusercontent.com` / `release-assets.githubusercontent.com`).

### Differential Downloads & Byte Matching

`autoUpdater.disableDifferentialDownload` is `true`, so clients download the complete `.exe`/`.zip` matching the exact signed release bytes. Even if differential (blockmap) downloading were ever enabled in the future, `GenericDifferentialDownloader` in `electron-updater` reconstructs the full installer file in `pending/` using unchanged ranges from the cached installer plus downloaded ranges from the remote release `.exe` — producing a byte-identical `.exe` whose bytes match `.exe.sig` (any reconstruction mismatch fails both SHA-512 and Ed25519 verification before execution).

---

## 3. Security Enforcements

- **Primary Ed25519 gate in `updater.ts` (Windows) & `mac-zip-updater.ts` (macOS):**
  - Verifies `<artifact>.sig` (v1 version-bound JSON manifest) against `UPDATE_PUBLIC_KEYS` using `crypto.verify` before running any installer or `ditto` extraction. Archive SHA-512 is streamed (`createReadStream`) against the signed manifest digest and feed digest.
  - On Windows (`win32`), `autoInstallOnAppQuit` stays `false` permanently (`BaseUpdater.addQuitHandler()` is never armed with a synchronous unverified quit handler). Updates verify **(i) immediately after download/cache-hit** in `update-downloaded` (UI locks the **Restart & Install** button in a `'verifying'` state until verification completes) and **(ii) immediately before every `quitAndInstall`**. Silent auto-install-on-quit is intentionally disabled on Windows — include in release notes that users click **Restart & Install** so every install passes pre-execution Ed25519 verification. Failed checks delete cached `.exe`/`.sig`/`update-info.json`.
  - Never rely on `NsisUpdater.verifyUpdateCodeSignature` alone (`electron-updater@6.8.9` skips that hook whenever `app-update.yml` has `publisherName == null`), and **never set or spoof `publisherName`** without a real Authenticode certificate (otherwise `electron-updater` rejects valid unsigned installers).
- **Canonical version normalization:** All signed manifests, update feed checks, and `isStrictlyNewerVersion` comparisons require canonical SemVer **without** a `"v"` prefix (e.g. `"1.0.8"`, never `"v1.0.8"`). `scripts/sign-update.mjs` and `scripts/release-signing-guard.mjs` normalize CLI/tag inputs (`"v1.0.8"` → `"1.0.8"`) and reject malformed version strings, while `verifySignedUpdateArtifact` refuses any feed or manifest carrying a `"v"`-prefixed version.
- **Anti-downgrade & anti-replay:** Strict semver comparison (`isStrictlyNewerVersion`) rejects any signed `manifest.version <= currentVersion` (mandatory `currentVersion`) and rejects signed manifests whose `version`, `platform`, `file`, or `size` disagrees with the running app / update feed.
- **Test hooks locked down:** Verification override hooks (`verifyEd25519`, `verifySha512`, `existsSync`, `statSize`, `readSignatureFile`, `fetchSignature`) and `testHooks` (`publicKeys`, `fetchSignature`, `removeFile`) have no env/CLI/IPC/config wiring and are explicitly ignored unless `NODE_ENV === 'test'`.
- **Origin & size bounds:** Allows downloads and `.sig` fetches (max `4 KiB`) only over `https://` from GitHub Releases hosts (or the explicit baked `https://` feed host in `app-update.yml`), capped at `1 GiB` (`MAX_UPDATE_ARCHIVE_BYTES`).

---

## 4. Key Rotation & Recovery

Because `UPDATE_PUBLIC_KEYS` embeds multiple trusted SPKI PEM keys (recommended `[PRIMARY_PUBLIC_KEY, BACKUP_PUBLIC_KEY]` from release #1):

1. **Routine rotation:**
   - Generate a new keypair offline (`dt-office-update-next.pem`).
   - Add the new public key to `UPDATE_PUBLIC_KEYS` (`[PRIMARY, BACKUP, NEXT]`) and ship a transition release signed with `PRIMARY`.
   - Once clients upgrade past that transition release, sign subsequent releases with `NEXT` and retire `PRIMARY` in a later update.
2. **Emergency recovery (if `PRIMARY` is lost or compromised):**
   - Generate a replacement primary key (`dt-office-update-v2.pem`), update `UPDATE_PUBLIC_KEYS` to remove the compromised key (`[V2_PUBLIC_KEY, BACKUP_PUBLIC_KEY]`), and sign the recovery release with the **offline `BACKUP` private key**.
   - Existing clients already trust `BACKUP_PUBLIC_KEY`, verify the recovery release cleanly, and migrate to `V2_PUBLIC_KEY`.

---

## 5. Known Remaining Risks (Rủi ro còn lại)

- **Windows per-machine / elevated NSIS TOCTOU window:** Current [`electron-builder.cjs`](../apps/shell/electron-builder.cjs) configures `nsis: { oneClick: false, allowToChangeInstallationDirectory: true }` without `perMachine: false` lock or `allowElevation: false`. Per `electron-builder` NSIS defaults (`oneClick: false` shows the install-mode wizard with `perMachine: false` default and `allowElevation: true`), a per-machine install or UAC-elevated update executes the `.exe` cached in user-writable `%LocalAppData%\...\pending\`. Between check `(ii)` and NSIS elevation, same-user local privilege escalation via file swap remains theoretically possible until installers are either restricted to non-elevated per-user installs or protected by Windows Authenticode (`publisherName`) + OS-level code signing.
- **Version freeze / holdback attack:** Signed manifests bind `(platform, version, file, size, sha512)` against downgrades to `<= currentVersion`, but do not yet include a monotonic timestamp/expiration pin. An attacker controlling an intermediate feed/CDN mirror can withhold newer releases and freeze clients on an older signed version that is still newer than what the client currently runs.
- **Bootstrap / First-Release Trust-On-First-Use (TOFU):** Any client running an older build prior to the first release embedding `UPDATE_PUBLIC_KEYS` receives that initial signed-update keyset via an unsigned (or non-Ed25519) channel / fresh installer download. Obtaining full OS-level code signing (Apple Developer ID + Notarization; Windows Authenticode + `publisherName`) remains essential to protect initial installs.

---

## 6. Migration Path: Apple Developer ID & Chứng chỉ Code Signing Windows

### macOS: Apple Developer ID + Notarization
1. Configure a Developer ID Application certificate (`CSC_LINK` / `CSC_KEY_PASSWORD` or local keychain).
2. Provide `APPLE_KEYCHAIN_PROFILE` or (`APPLE_ID` + `APPLE_APP_SPECIFIC_PASSWORD` + `APPLE_TEAM_ID`) so `notarize-dmg.js` notarizes and staples `.app` / `.dmg`.
3. Keep the Team ID consistent so Squirrel.Mac validates updates natively, then phase out the fallback bypass once all users are on Developer ID builds.

### Chứng chỉ code signing Windows: lộ trình
Hiện tại bản Windows chưa dùng `scripts/win-sign.cjs` và **không** cấu hình `publisherName` trong `electron-builder.cjs`. Lộ trình khi có chứng chỉ code signing thật:
1. Mua chứng chỉ Authenticode OV/EV hoặc thiết lập **Microsoft Trusted Signing** (`azureSignOptions`) / DigiCert KeyLocker (`CSC_LINK` hoặc `signtoolOptions`).
2. Ký **toàn bộ** PE binaries trước/trong đóng gói: cả helper binaries trong `extraResources` (`xlsx-sidecar.exe`, `win-ocr.exe` — Smart App Control / WDAC có thể chặn tiến trình con chưa ký) lẫn `DT Office.exe`, NSIS uninstaller và bộ cài NSIS Setup `.exe`.
3. **Chỉ sau khi có chứng chỉ Authenticode thật**, cấu hình `win.publisherName` khớp chính xác `CN` trên chứng chỉ để `electron-builder` ghi `publisherName` vào `app-update.yml` và kích hoạt xác thực Authenticode gốc của `NsisUpdater` song song với lớp Ed25519 trong `updater.ts`.

---

## 7. Opt-in Compression & DMG Format Benchmarks (Phase 5.2)

By default, [`apps/shell/electron-builder.cjs`](../apps/shell/electron-builder.cjs) leaves `compression` (`"normal"`) and `dmg.format` (`"UDZO"`) unchanged for fast contributor builds and broad compatibility (`"LSMinimumSystemVersion" = "12.0"` in Electron `43.8.3` comfortably supports `"ULFO"` which targets macOS `10.11+`; `"ULMO"` is not supported by `electron-builder` `app-builder-lib` schema).

To measure installer size differences locally before switching defaults:

```bash
# Baseline (default normal / UDZO)
npm run dist:mac && npm run dist:win

# Maximum archive compression + LZFSE DMG (macOS 10.11+)
GENOFFICE_BUILD_COMPRESSION=maximum GENOFFICE_DMG_FORMAT=ULFO npm run dist:mac
GENOFFICE_BUILD_COMPRESSION=maximum npm run dist:win
```

---

## 8. Mandatory Build & Renderer Bundle Checks (`npm run check:build`)

Before every release, CI check, or packaging run, execute:

```bash
npm run check:build
```

This runs:
1. `npm run build:all` across all 8 buildable workspaces (`docs`, `sheets`, `slides`, `pdf`, `markdown`, `html`, `@genoffice/cli`, and `shell`), failing immediately if `@genoffice/cli` pulls in `electron` (`findElectronRequires`) or any renderer bundle fails `electron-vite`.
2. `node scripts/check-renderer-bundles.mjs` scanning every `out/renderer/` bundle to ensure zero `secret-store`, `node:fs`, `node:path`, `keytar`, `enc:v1:`, or `safeStorage` leakage into browser code.

You can run CLI-only build verification with `npm run check:build:cli` and isolated CLI runtime checks with `node scripts/smoke-cli-dist.mjs`.

---

## 9. Quy trình thử tay `safeStorage` trên macOS ký ad-hoc & Hành vi khi giải mã thất bại

### Quy trình thử tay `safeStorage` trên macOS ký ad-hoc

1. **Cài bản A:** Mở bản đóng gói `DT Office.app` (bản A, ký ad-hoc). Nếu macOS Gatekeeper chặn lần đầu, chạy chuột phải → **Open** (hoặc gỡ quarantine trên máy thử cá nhân) và khởi chạy bình thường.
2. **Lưu khóa:** Vào **Cài đặt → Mô hình AI / Tìm kiếm tài liệu**, nhập một API key thử (ví dụ Gemini hoặc OpenRouter) và bấm **Lưu**. Xác nhận file `~/Library/Application Support/DT Office/ai-settings.json` và/hoặc `app-settings.json` có chuỗi bắt đầu bằng `enc:v1:...` (không chứa plaintext) với quyền file `0600`.
3. **Cập nhật lên bản B:** Thực hiện cập nhật sang bản B mới hơn (bản ad-hoc mới hoặc thay bundle `.app` ký bằng ad-hoc identity khác) rồi khởi chạy bản B.
4. **Kiểm tra giải mã / hỏi Keychain:**
   - Quan sát xem Keychain Access có hiện hộp thoại hỏi quyền truy cập mục `DT Office Safe Storage` cho bản B hay không (tùy cấu hình ad-hoc/ACL trên macOS).
   - Nếu người dùng chọn **Allow / Always Allow** và CDHash/ACL hợp lệ: bản B giải mã bình thường, không đòi nhập lại.
   - Nếu macOS Keychain từ chối ACL (vì đổi chữ ký ad-hoc) hoặc `safeStorage` không giải mã được: chuyển sang đường khôi phục bên dưới.
5. **Đường nhập lại & bảo toàn khóa:** Mở **Cài đặt** ở bản B:
   - Ô nhập khóa bị lỗi giải mã hiển thị thông báo **"Khóa không đọc được, hãy nhập lại."** (thay vì im lặng như chưa từng có khóa).
   - Thử đổi một cài đặt khác (ví dụ đổi model mặc định hoặc bật/tắt tùy chọn tìm kiếm) và bấm **Lưu** mà chưa nhập lại khóa: kiểm tra file JSON trên đĩa vẫn **giữ nguyên** chuỗi `enc:v1:...` cũ (không bị ghi chuỗi rỗng đè mất).
   - Nhập lại khóa API mới và bấm **Lưu**: kiểm tra file trên đĩa được mã hóa thành `enc:v1:...` mới và cảnh báo biến mất.

### Hành vi khi giải mã thất bại

- **Khi chưa đăng ký cipher (`SECRET_CIPHER_UNREGISTERED` — CLI chạy độc lập / trước `app.whenReady()`):** `tryDecryptSecret` trả `value: ''` kèm mã lỗi `SECRET_CIPHER_UNREGISTERED`. CLI in rõ thông báo: `"khóa API được mã hóa bởi DT Office; hãy đặt biến môi trường GEMINI_API_KEY hoặc chạy qua DT Office"`. Không tự ý ghi đè plaintext hay xóa chuỗi `enc:v1:...`.
- **Khi cipher không khả dụng (`SECRET_CIPHER_UNAVAILABLE`) hoặc Keychain từ chối / blob hỏng (`SECRET_DECRYPT_FAILED` / `SECRET_INVALID_RESULT`):**
  - Tiến trình main trả về khóa rỗng cho slot đó và báo slot tương ứng qua `home:unreadable-secrets` để UI hiển thị cảnh báo **"Khóa không đọc được, hãy nhập lại."**.
  - Mọi thao tác lưu cấu hình khác (`ai:set-settings` tại `docs`/`sheets`/`slides`, `home:set-file-search-settings` tại `shell`) đi qua `prepareAiSettingsForSave` / `prepareKeyRecordForSave`, bảo toàn nguyên vẹn giá trị `enc:v1:...` trên đĩa cho tới khi người dùng nhập khóa mới thay thế.
  - Khi ghi khóa mới trong môi trường `safeStorage` không khả dụng, ứng dụng giữ quyền `0o600` (không xóa dữ liệu đã mã hóa đang tồn tại, và `migrateLegacyPlaintextSecrets` chỉ xóa `.env` / `~/.pdf2word_config.json` sau khi kiểm tra đọc-ngược giải mã khớp hoàn toàn).
