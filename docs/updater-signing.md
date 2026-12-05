# Signing Auto-Updates (Ed25519 Detached Signatures & Platform Code Signing)

DT Office verifies downloaded update artifacts on both **macOS (`.zip` fallback)** and **Windows (NSIS `.exe`)** using **detached Ed25519 signatures (`.sig`)** checked against the hardcoded SPKI public key list **`UPDATE_PUBLIC_KEYS`** in [`apps/shell/src/shared/update-signing.ts`](../apps/shell/src/shared/update-signing.ts) (re-exported by [`apps/shell/src/main/mac-zip-updater.ts`](../apps/shell/src/main/mac-zip-updater.ts)).

Until a valid public key is embedded in `UPDATE_PUBLIC_KEYS`, update verification fails closed and refuses installation.

---

## 1. Generate a Signing Keypair

Generate an Ed25519 keypair **outside the repository** (`gen-update-key.mjs` refuses paths inside the repo and writes the private key with `0600` permissions):

```bash
node scripts/gen-update-key.mjs --out ~/.secrets/dt-office-update-ed25519.pem
```

1. Store `~/.secrets/dt-office-update-ed25519.pem` in your offline password manager / CI secret store (`UPDATE_SIGNING_KEY` or `UPDATE_SIGNING_KEY_PATH`). **Never commit it.**
2. Copy the `BEGIN PUBLIC KEY ... END PUBLIC KEY` output printed to stdout into `UPDATE_PUBLIC_KEYS` in [`apps/shell/src/shared/update-signing.ts`](../apps/shell/src/shared/update-signing.ts).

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
- **Anti-downgrade & anti-replay:** Strict semver comparison (`isStrictlyNewerVersion`) rejects any signed `manifest.version <= currentVersion` (mandatory `currentVersion`) and rejects signed manifests whose `version`, `platform`, `file`, or `size` disagrees with the running app / update feed.
- **Origin & size bounds:** Allows downloads and `.sig` fetches (max `4 KiB`) only over `https://` from GitHub Releases hosts (or the explicit baked `https://` feed host in `app-update.yml`), capped at `1 GiB` (`MAX_UPDATE_ARCHIVE_BYTES`).

---

## 4. Key Rotation

Because `UPDATE_PUBLIC_KEYS` accepts an array of SPKI PEM keys:

1. Generate the new private key outside the repo (`~/.secrets/dt-office-update-v2.pem`).
2. Add the **new** public key alongside the **old** public key (`[NEW_PUBLIC_KEY, OLD_PUBLIC_KEY]`), and ship a transition release signed with the old key.
3. Once clients upgrade past the transition version, sign subsequent releases with the new key and remove the old public key in a later release.

---

## 5. Migration Path: Apple Developer ID & Chứng chỉ Code Signing Windows

### macOS: Apple Developer ID + Notarization
1. Configure a Developer ID Application certificate (`CSC_LINK` / `CSC_KEY_PASSWORD` or local keychain).
2. Provide `APPLE_KEYCHAIN_PROFILE` or (`APPLE_ID` + `APPLE_APP_SPECIFIC_PASSWORD` + `APPLE_TEAM_ID`) so `notarize-dmg.js` notarizes and staples `.app` / `.dmg`.
3. Keep the Team ID consistent so Squirrel.Mac validates updates natively, then phase out the fallback bypass once all users are on Developer ID builds.

### Chứng chỉ code signing Windows: lộ trình
Hiện tại bản Windows chưa dùng `scripts/win-sign.cjs` và **không** cấu hình `publisherName` trong `electron-builder.cjs`. Lộ trình khi có chứng chỉ code signing thật:
1. Mua chứng chỉ Authenticode OV/EV hoặc thiết lập **Microsoft Trusted Signing** (`azureSignOptions`) / DigiCert KeyLocker (`CSC_LINK` hoặc `signtoolOptions`).
2. Ký **toàn bộ** PE binaries trước/trong đóng gói: cả helper binaries trong `extraResources` (`xlsx-sidecar.exe`, `win-ocr.exe` — Smart App Control / WDAC có thể chặn tiến trình con chưa ký) lẫn `DT Office.exe`, NSIS uninstaller và bộ cài NSIS Setup `.exe`.
3. **Chỉ sau khi có chứng chỉ Authenticode thật**, cấu hình `win.publisherName` khớp chính xác `CN` trên chứng chỉ để `electron-builder` ghi `publisherName` vào `app-update.yml` và kích hoạt xác thực Authenticode gốc của `NsisUpdater` song song với lớp Ed25519 trong `updater.ts`.
