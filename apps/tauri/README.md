# DT Office Lite (Tauri trial, phase 4)

A macOS arm64 build of DT Office on [Tauri 2](https://tauri.app) instead of
Electron. It hosts the **Word** (phase 2), **Markdown**, **HTML**, **Sheets**,
**Slides** and **PDF** (phase 4) editors, and bundles Node for the genoffice
CLI and its MCP server; the Electron build stays the daily driver and is not
touched by anything here.

Status and measurements: [docs/tauri/giai-doan-1.md](../../docs/tauri/giai-doan-1.md),
[docs/tauri/giai-doan-2.md](../../docs/tauri/giai-doan-2.md),
[docs/tauri/giai-doan-3.md](../../docs/tauri/giai-doan-3.md),
[docs/tauri/giai-doan-4.md](../../docs/tauri/giai-doan-4.md).

## How it fits together

```
apps/markdown/src/renderer   ─┐  unchanged React renderers
apps/html/src/renderer       ─┤
apps/docs/src/renderer       ─┤
apps/*/src/preload/index.ts  ─┤  unchanged preloads, rebuilt with `electron`
                              │  aliased to src/compat/electron-shim.ts
src/compat/                   │  ipcRenderer.invoke(channel, ...args)
                              ▼     → invoke('ipc_invoke', { channel, args })
src-tauri/src/ipc.rs            answers the channels (files, dialogs, settings)
src-tauri/src/pdf*.rs           PDF export / print through WebKit
src-tauri/src/protocols.rs      md-asset:, html-asset:, html-preview:, dto-print:
src-tauri/src/docs.rs           the Word editor's channels (open, save, PDF, print)
src-tauri/src/fonts.rs          font metrics for the Word layout (port of font-metrics)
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

- **Word documents** reach the editor once, through a one-shot
  `genoffice-docx-media://handoff/<token>` URL. Binary IPC arguments
  (ArrayBuffer, typed arrays) travel as `{ __dtoBytes: base64 }`.
- **Word PDF and print** (`src/compat/docs-handlers.ts`). The editor prints
  its own window on paper of the document's page size with zero margins
  (`pdf::print_webview`). WebKit prints a CSS pixel as 0.8 pt where Chromium
  prints 0.75 pt, so a print-only `html { zoom: 0.9375 }` keeps sizes equal to
  Electron's. Grouped exports and internal links are merged with pdf-lib in
  the page.

- **Phase 3 (shell and Word editor).** Document windows open as native
  macOS window tabs of the focused document window (View → Open Documents in
  Tabs turns it off; `DTO_TABS=0` and `DTO_WINDOW_SIZE` runs keep separate
  windows). Cmd+Q asks Save / Don't Save / Cancel for each open document
  before quitting. Password-protected `.docx` files open and save
  (`docx_password.rs`: `office-crypto` decrypts, `ms-offcrypto-writer` writes
  Agile AES-256 like Word). Crash-recovery copies are written every 30 s
  while edits are unsaved (`recovery.rs`) and offered on the next open. The
  editor's own right-click menu replaces WebKit's. Insert Picture, Save Image
  As and Copy Image work (`src/compat/image-handlers.ts`).

- **Phase 4 (Node, MCP, Sheets, Slides, PDF).** `scripts/stage-node.mjs`
  stages `src-tauri/node-resources` (official Node 22, SHA-256 checked; the
  genoffice CLI; PDFium/HarfBuzz/rhwp wasm; the xlsx-sidecar engine) and
  `tauri.node.conf.json` bundles it into `Contents/Resources`, laid out like
  the Electron build. DT Office → Connect MCP to Claude… (`mcp.rs`) writes
  Claude Desktop's config and runs `genoffice mcp install claude-code`.
  Sheets, Slides and PDF keep their Electron main-process code: it runs in
  that Node as a sidecar (`sidecar/`, bundled by `scripts/build-sidecar.mjs`
  with `electron` aliased to `sidecar/electron.ts`). Each document window is
  one fake `WebContents`; `src-tauri/src/sidecar.rs` forwards the windows'
  IPC, menu commands and close requests as newline-delimited JSON on stdio
  and answers the sidecar's calls (dialogs, open path, print, print to PDF,
  window title). AI channels (`ai:*`, `project:resolveChat`) are not ported.

Not ported in the Word editor: the printer list (print goes through the
system dialog), AI, spelling (WebKit's spelling suggestions are not in the
editor's menu), mail merge, Markdown/HTML export. Quitting from the Dock
icon is not intercepted: unsaved edits there survive only as a recovery copy.

Not ported in phase 1 (these channels report "not ported"): AI chat and
image generation, wiki index/backlinks/graph (empty answers), image hosting,
pasted-image assets, Markdown → PNG export, HTML → Word export, single-file
HTML export, drag-to-open.

## Build

```bash
npm ci
npm run build:web -w @genoffice/tauri       # renderers + launcher into apps/tauri/dist
npm run build:mac -w @genoffice/tauri       # on a Mac: unsigned .app + .dmg
# with Node, the CLI/MCP server and Sheets, Slides, PDF (what CI ships):
npm run build -w @genoffice/cli
node apps/tauri/scripts/stage-node.mjs --arch arm64 --platform darwin
npm run build:mac:node -w @genoffice/tauri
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
| `DTO_LAYOUT_PROBE_OUT=<file>`                 | Word editor: measure the layout (`src/probe`), write JSON to `<file>`, then exit         |
| `DTO_LAYOUT_PROBE_CASES=<file>`               | truth cases (JSON) for the layout probe                                                  |
| `DTO_WINDOW_SIZE=<w>x<h>`                     | size of new document windows                                                             |

`scripts/mac/measure.sh <A.app> <B.app> [doc]` compares installed size, time
to first window and memory of two app bundles on a Mac.

Word layout against Electron (CI runs all of this):

```bash
node scripts/layout/probe-tauri.mjs --exe <Lite binary> --out tauri.json
node scripts/layout/probe-electron.mjs --out electron.json   # needs docs + shell built
node scripts/layout/compare.mjs --tauri tauri.json --electron electron.json --out layout.md
scripts/mac/docx-pdf-compare.sh <Lite.app> <out-dir> <python with pymupdf>
```

The probe measures page count, the first characters of every page, the
position of every block, and the Word truth cases of
`packages/docx-engine/tests/fixtures/truths`.
