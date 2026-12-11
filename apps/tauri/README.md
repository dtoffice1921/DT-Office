# DT Office Lite (Tauri trial, phase 1)

A macOS arm64 build of DT Office on [Tauri 2](https://tauri.app) instead of
Electron. Phase 1 hosts only the **Markdown** and **HTML** editors; the
Electron build stays the daily driver and is not touched by anything here.

Status and measurements: [docs/tauri/giai-doan-1.md](../../docs/tauri/giai-doan-1.md).

## How it fits together

```
apps/markdown/src/renderer   ─┐  unchanged React renderers
apps/html/src/renderer       ─┤
apps/*/src/preload/index.ts  ─┤  unchanged preloads, rebuilt with `electron`
                              │  aliased to src/compat/electron-shim.ts
src/compat/                   │  ipcRenderer.invoke(channel, ...args)
                              ▼     → invoke('ipc_invoke', { channel, args })
src-tauri/src/ipc.rs            answers the channels (files, dialogs, settings)
src-tauri/src/pdf*.rs           PDF export / print through WebKit
src-tauri/src/protocols.rs      md-asset:, html-asset:, html-preview:, dto-print:
src-tauri/src/windows.rs        one window per document, close-with-save prompt
```

- **IPC compatibility.** Every preload call keeps its Electron channel name.
  Main → renderer messages are Tauri events named `eipc/<channel>` whose
  payload is the listener's argument list. A channel that is not ported fails
  with `tauri-compat: channel '<name>' is not ported…` instead of hanging.
- **JS-side handlers** (`src/compat/js-handlers.ts`) answer channels whose
  logic is already renderer-safe TypeScript (AI panel prefs, the HTML
  preview `<base>`).
- **PDF.** A hidden web view loads the print document from `dto-print://`;
  when fonts and images are decoded, macOS runs
  `WKWebView printOperationWithPrintInfo:` as an `NSPrintSaveJob` (A4, 0.6 in
  margins, backgrounds on), the closest equivalent of Electron's `printToPDF`.
  Print uses the same path with the system print panel.
- **`md-asset:` URLs.** Tauri scheme handlers cannot receive a scheme URL
  without a host, so `src/compat/md-asset-host.ts` stores
  `md-asset://local/<path>` in the DOM while the renderer keeps seeing the
  `md-asset:///<path>` it wrote.

Not ported in phase 1 (these channels report "not ported"): AI chat and
image generation, wiki index/backlinks/graph (empty answers), image hosting,
pasted-image assets, Markdown → PNG export, HTML → Word export, single-file
HTML export, drag-to-open, tabs.

## Build

```bash
npm ci
npm run build:web -w @genoffice/tauri       # renderers + launcher into apps/tauri/dist
npm run build:mac -w @genoffice/tauri       # on a Mac: unsigned .app + .dmg
```

CI builds the Mac app in `.github/workflows/tauri-mac.yml` (artifact
`DT-Office-Lite-macos-arm64`). The bundle is only ad-hoc signed
(`signingIdentity: "-"`), so Gatekeeper blocks the first launch of a
downloaded copy: allow it under System Settings → Privacy & Security, or run
`xattr -cr "/Applications/DT Office Lite.app"`. Without the ad-hoc signature
macOS reports the app as "damaged".

On Linux the same crate builds against WebKitGTK (`libwebkit2gtk-4.1-dev`),
which is how the export pipeline is exercised outside a Mac.

## Test hooks

| Variable                                      | Effect                                                                                   |
| --------------------------------------------- | ---------------------------------------------------------------------------------------- |
| `DTO_SMOKE_EXPORT=1` + `DTO_EXPORT_DIR=<dir>` | every opened document exports itself to PDF in `<dir>`, then the app exits (0 = written) |
| `DTO_REPORT_READY=1`                          | prints `DTO_READY window=<label> ms=<since start>` when a page has painted               |
| `DTO_DUMP_PRINT_DIR=<dir>`                    | keeps each print document as HTML, to compare engines                                    |
| `DTO_DEBUG=1`                                 | logs print-window progress                                                               |

`scripts/mac/measure.sh <A.app> <B.app> [doc]` compares installed size, time
to first window and memory of two app bundles on a Mac.
