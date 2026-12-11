/**
 * The Word editor's PDF and print channels, answered in JS around the native
 * print path (pdf.rs `print_webview`).
 *
 * The editor prints its own window: its print stylesheet shows only the
 * pagination preview, one `.pv-page` per sheet, on paper of the document's
 * size with zero margins. Two engine differences are bridged here:
 *
 * - Scale. Chromium prints a CSS pixel as 0.75 pt; WebKit on macOS as 0.8 pt.
 *   Rust sets the print system's own scale (pdf.rs `sheet_scale`), folding in
 *   the renderer's print `scale` (print-zoom.ts), which is passed through. A
 *   CSS `html { zoom }` would do the same on screen, but WebKit then ignores
 *   the sheets' `break-after: page` and slices the print continuously.
 * - Merging. Electron merges grouped exports and stamps the internal links
 *   with pdf-lib in the main process; here pdf-lib runs in the page and Rust
 *   only writes the finished bytes.
 */
import type { PdfInternalLink } from '../../../docs/src/shared/ipc'
import { FALL_THROUGH, type HandlerContext, type JsHandler } from './ipc-renderer'

const STYLE_ID = 'dto-tauri-print-style'

/**
 * The style in place while a print job runs: it renders every preview sheet.
 * The sheets are `content-visibility: auto`, and WebKit's print operation on
 * macOS keeps the skipped (off-screen) ones empty even though the print
 * stylesheet asks for them.
 */
export const PRINT_STYLE = '.pv-page { content-visibility: visible !important; }'

function nextFrame(win: Window | null): Promise<void> {
  return new Promise((resolve) => {
    if (!win || typeof win.requestAnimationFrame !== 'function') {
      setTimeout(resolve, 16)
      return
    }
    win.requestAnimationFrame(() => resolve())
  })
}

/** Run `job` with the print style in place; it is removed afterwards. */
export async function withPrintStyle<T>(
  doc: Document | undefined,
  job: () => Promise<T>,
): Promise<T> {
  if (!doc) return job()
  doc.getElementById(STYLE_ID)?.remove()
  const style = doc.createElement('style')
  style.id = STYLE_ID
  style.textContent = PRINT_STYLE
  doc.head.appendChild(style)
  try {
    // let the sheets that were skipped lay out and paint before printing
    await nextFrame(doc.defaultView)
    await nextFrame(doc.defaultView)
    return await job()
  } finally {
    style.remove()
  }
}

export function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i)
  return bytes
}

/** One PDF from the printed groups, with the renderer's internal links. */
export async function mergePdfParts(parts: Uint8Array[], links: unknown): Promise<Uint8Array> {
  const hasLinks = Array.isArray(links) && links.length > 0
  if (parts.length === 1 && !hasLinks) return parts[0]
  // loaded on demand: the shim is shared with the Markdown and HTML editors
  const [{ PDFDocument }, { addPdfInternalLinks }] = await Promise.all([
    import('pdf-lib'),
    import('../../../docs/src/main/pdf-links'),
  ])
  const merged = await PDFDocument.create()
  for (const bytes of parts) {
    const part = await PDFDocument.load(bytes)
    const pages = await merged.copyPages(part, part.getPageIndices())
    for (const page of pages) merged.addPage(page)
  }
  if (hasLinks) addPdfInternalLinks(merged, links as PdfInternalLink[])
  return merged.save()
}

interface PrintBuffer {
  ok: boolean
  base64?: string
  error?: string
}

async function writeMerged(
  context: HandlerContext,
  defaultName: unknown,
  parts: Uint8Array[],
  outPath: unknown,
  links: unknown,
): Promise<unknown> {
  let bytes: Uint8Array
  try {
    bytes = await mergePdfParts(parts, links)
  } catch (error) {
    return { ok: false, error: String(error) }
  }
  return context.forwardInvoke('docs:write-merged-pdf', [
    typeof defaultName === 'string' ? defaultName : '',
    bytes,
    typeof outPath === 'string' ? outPath : null,
  ])
}

export function createDocsHandlers(
  doc: Document | undefined = globalThis.document,
): Record<string, JsHandler> {
  const printBuffer = (context: HandlerContext, w: unknown, h: unknown, scale: unknown) =>
    withPrintStyle(doc, () =>
      context.forwardInvoke('docs:print-pdf-buffer', [w, h, scale]),
    ) as Promise<PrintBuffer>

  return {
    // (defaultName, pageWidthTwips, pageHeightTwips, outPath?, scale?, links?)
    'docs:export-pdf': async (context, args) => {
      const [defaultName, w, h, outPath, scale, links] = args
      const printed = await printBuffer(context, w, h, scale)
      if (!printed?.ok || typeof printed.base64 !== 'string') {
        return { ok: false, error: printed?.error ?? 'print failed' }
      }
      return writeMerged(context, defaultName, [base64ToBytes(printed.base64)], outPath, links)
    },
    // (pageWidthTwips, pageHeightTwips, scale?)
    'docs:print-pdf-buffer': (context, args) => printBuffer(context, args[0], args[1], args[2]),
    // (defaultName, base64Parts, outPath?, links?)
    'docs:save-merged-pdf': (context, args) => {
      const [defaultName, base64Parts, outPath, links] = args
      if (!Array.isArray(base64Parts) || base64Parts.some((p) => typeof p !== 'string')) {
        return { ok: false, error: 'docs: bad export request' }
      }
      return writeMerged(
        context,
        defaultName,
        (base64Parts as string[]).map(base64ToBytes),
        outPath,
        links,
      )
    },
    // (scale?, job?, paper?)
    'docs:print': (context, args) =>
      withPrintStyle(doc, () => context.forwardInvoke('docs:print', args)),
    // Electron blocks the renderer here until the main process has the menu
    // request; nothing waits on it without a native context menu bridge
    'docs:context-menu-claim': () => null,
    'docs:context-menu-arm': () => null,
  }
}

export { FALL_THROUGH }
