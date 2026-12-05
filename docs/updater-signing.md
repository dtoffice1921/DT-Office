# Signing macOS Auto-Updates (Ed25519 Fallback & Migration Guide)

DT Office builds that are currently ad-hoc signed cannot pass Squirrel.Mac's Developer ID validation during auto-update. To keep updates secure without disabling signature verification, the macOS ZIP fallback ([`apps/shell/src/main/mac-zip-updater.ts`](../apps/shell/src/main/mac-zip-updater.ts)) requires a **detached Ed25519 signature** (`.sig`) verified against the SPKI public key(s) embedded in the app (`MAC_UPDATE_PUBLIC_KEYS`).

Until a valid public key is configured, the updater fails closed and refuses fallback installation.

---

## 1. Generate a Signing Keypair

Generate an Ed25519 keypair **outside the repository** (the script refuses paths inside the repo and writes the private key with `0600` permissions):

```bash
node scripts/gen-update-key.mjs --out ~/.secrets/dt-office-update-ed25519.pem
```

1. Store `~/.secrets/dt-office-update-ed25519.pem` in your offline password manager / CI secret store (`UPDATE_SIGNING_KEY` or `UPDATE_SIGNING_KEY_PATH`). **Never commit it.**
2. Copy the `BEGIN PUBLIC KEY ... END PUBLIC KEY` output printed to stdout into `MAC_UPDATE_PUBLIC_KEYS` in [`apps/shell/src/main/mac-zip-updater.ts`](../apps/shell/src/main/mac-zip-updater.ts).

---

## 2. Sign macOS Releases

### Automated via Release Wrapper (`scripts/run-release-builder.mjs`)

Export either `UPDATE_SIGNING_KEY_PATH` (file path) or `UPDATE_SIGNING_KEY` (PEM string) before running a release build:

```bash
export UPDATE_SIGNING_KEY_PATH=~/.secrets/dt-office-update-ed25519.pem
npm run release -w @genoffice/shell
```

`run-release-builder.mjs` fails fast if publishing a macOS release without a signing key. During `afterAllArtifactBuild` ([`apps/shell/build/notarize-dmg.js`](../apps/shell/build/notarize-dmg.js)), every built `.zip` gets a matching `<archive>.zip.sig` attached to the upload artifacts.

### Manual Signing (`scripts/sign-update.mjs`)

To sign an existing `.zip` archive manually:

```bash
node scripts/sign-update.mjs \
  --zip apps/shell/release/DT-Office-1.0.8-arm64-mac.zip \
  --key ~/.secrets/dt-office-update-ed25519.pem
```

Upload both `DT-Office-<version>-arm64-mac.zip` and `DT-Office-<version>-arm64-mac.zip.sig` to the GitHub Release over HTTPS (`github.com` / `objects.githubusercontent.com` / `release-assets.githubusercontent.com`).

---

## 3. Security Enforcements in `mac-zip-updater.ts`

1. **Ed25519 verification before extraction**: Verifies the detached `.sig` with `crypto.verify` against `MAC_UPDATE_PUBLIC_KEYS` before `ditto` extraction or `xattr -dr com.apple.quarantine`. SHA-512 remains as a secondary integrity check.
2. **Anti-downgrade**: Rejects any release whose version is `<=` the running app version (and verifies staged `Info.plist` version).
3. **Origin & size bounds**: Allows downloads/signature fetches only over `https://` from GitHub Releases hosts (or the explicit baked `https://` feed host in `app-update.yml`), capped at `1 GiB` (`MAX_UPDATE_ARCHIVE_BYTES`).

---

## 4. Key Rotation

Because `MAC_UPDATE_PUBLIC_KEYS` accepts an array of SPKI PEM keys:

1. Generate the new private key outside the repo (`~/.secrets/dt-office-update-v2.pem`).
2. Add the **new** public key alongside the **old** public key in `MAC_UPDATE_PUBLIC_KEYS` (`[NEW_PUBLIC_KEY, OLD_PUBLIC_KEY]`), and ship a transition release signed with the **old** key (or dual-verify transition window).
3. Once clients have upgraded past the transition version, sign subsequent releases with the **new** private key and remove the old public key from `MAC_UPDATE_PUBLIC_KEYS` in a later release.

---

## 5. Migration Path to Apple Developer ID + Notarization

Once Apple Developer ID signing & notarization credentials are ready:

1. Configure Developer ID Application certificate (`CSC_LINK` / `CSC_KEY_PASSWORD` in CI or login keychain locally).
2. Provide `APPLE_KEYCHAIN_PROFILE` or (`APPLE_ID` + `APPLE_APP_SPECIFIC_PASSWORD` + `APPLE_TEAM_ID`) so `electron-builder` + [`apps/shell/build/notarize-dmg.js`](../apps/shell/build/notarize-dmg.js) notarize and staple `.app` / `.dmg`.
3. Keep the Team ID consistent across releases so Squirrel.Mac validates signatures natively, then remove the ad-hoc `mac-zip-updater.ts` bypass once all installed users are on a Developer ID build.
