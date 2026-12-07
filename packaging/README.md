# Linux packaging: Flatpak, NixOS and Docker

The release pipeline publishes AppImage, deb and rpm artifacts (see
`apps/shell/electron-builder.cjs`). This directory adds community-maintained
routes requested in genoffice#1858. All wrap the published release artifacts —
they do not rebuild the Electron/Rust source tree — so they track the official
binaries bit for bit.

These community wrappers track upstream release artifacts and are **unverified**
on Linux/Windows in the DTOffice 1.1.0 release (check hashes & test on target OS before use).

## Flatpak

`flatpak/com.genoffice.app.json` installs the deb via the Flatpak `extra-data`
mechanism: flatpak downloads the pinned deb from GitHub Releases at install
time (size + sha256 verified), and the first launch unpacks it into
`/app/extra/app` (`apply_extra`, plain Python 3) and starts it through Zypak,
which ships in `org.electronjs.Electron2.BaseApp` and adapts Electron's own
sandbox to the Flatpak sandbox.

Build and install locally from a repo checkout:

```sh
flatpak remote-add --if-not-exists flathub https://dl.flathub.org/repo/flathub.repo
flatpak install flathub org.freedesktop.Sdk//24.08 org.electronjs.Electron2.BaseApp//24.08
flatpak-builder --user --install --force-clean build-dir packaging/flatpak/com.genoffice.app.json
flatpak run com.genoffice.app
```

Notes:

- File type associations, the icon set and the desktop entry come from the repo
  (`apps/shell/build/icons`); the deb's payload only provides the app itself.
- The bundled `dtoffice` command line works inside the sandbox, e.g.:
  `flatpak run --command=/app/extra/app/opt/DTOffice/resources/cli/dtoffice com.genoffice.app --help`
- The deb carries an in-app updater feed baked for the native install layout;
  under Flatpak `/app` is read-only, so updates must go through Flatpak, not
  the app's update dialog.
- The manifest wraps the upstream Linux `.deb` release artifact and is unverified in DTOffice 1.1.0. Before publishing, update the `version`, `url`, `sha256` and `size` of the `extra-data` source (and the `<release>` entry in `com.genoffice.app.metainfo.xml`).

## NixOS

`nix/genoffice.nix` wraps the upstream AppImage with `appimageTools` (no source
rebuild), installs the repo's icon set plus a desktop entry, and declares the
two libraries Electron dlopens from the host (`libsecret` for keyring-backed
API-key storage, `nss`):

```sh
nix-build packaging/nix
./result/bin/dtoffice
```

The expression reads the repo's icon files, so run it from a repo checkout. On
a new release, bump `version` and the `hash` in `nix/genoffice.nix`.

Known caveat: the nix store is mounted `nosuid`, so Chromium can abort with
"The SUID sandbox helper binary was found, but is not configured correctly"
when the AppImage's `chrome-sandbox` is present but not setuid. In that case
launch with `dtoffice --no-sandbox` (the flag passes through the wrapper); the
Flatpak route keeps the real sandbox via Zypak instead.

## Docker

`docker/` builds a headless image for batch PDF conversion; see
`docker/README.md`.
