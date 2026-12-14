/**
 * True inside the Tauri ("Lite") shell, whose web view is WebKit (WKWebView on
 * macOS) rather than Electron's Chromium. Lite-only tweaks check this so the
 * Electron build keeps its tested behavior unchanged.
 */
export function isLiteShell(): boolean {
  return typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window
}
