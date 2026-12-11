/**
 * The Markdown renderer prints by loading the print HTML into a hidden iframe
 * and calling `print()` on it. WKWebView ignores `window.print()` unless the
 * host app implements printing for the page, so in the Tauri build the iframe's
 * `print` sends its document to the native print path instead (the system
 * print panel), then fires `afterprint`, which the renderer waits for.
 */

/** Margins come from the native print info; the dialog-only @page rule would double them. */
const DIALOG_PAGE_RULE = '<style>@page { margin: 0.6in; }</style>'

export function serializePrintDocument(doc: Document): string {
  return `<!DOCTYPE html>\n${doc.documentElement.outerHTML.replace(DIALOG_PAGE_RULE, '')}`
}

export function installPrintBridge(
  target: Document,
  print: (html: string) => Promise<unknown>,
): void {
  // iframe load does not bubble, but a capturing listener on the document sees it
  // before the renderer's own onload handler runs
  target.addEventListener(
    'load',
    (event) => {
      const frame = event.target
      if (!(frame instanceof HTMLIFrameElement)) return
      const win = frame.contentWindow
      const doc = frame.contentDocument
      if (!win || !doc) return
      win.print = () => {
        void print(serializePrintDocument(doc))
          .catch((err: unknown) => console.error('[tauri-compat] print failed:', err))
          .finally(() => win.dispatchEvent(new Event('afterprint')))
      }
    },
    true,
  )
}
