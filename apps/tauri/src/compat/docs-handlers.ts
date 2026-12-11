/**
 * The Word editor's PDF and print channels, answered in JS around the native
 * print path (pdf.rs `print_webview`).
 *
 * The editor prints its own window: its print stylesheet shows only the
 * pagination preview, one `.pv-page` per sheet, on paper of the document's
 * size with zero margins.
 *
 * On macOS the sheets are taken one by one instead (sheets_macos.rs): the web
 * view lays the page out for print media, WebKit makes a one-page PDF of each
 * sheet's rectangle, and pdf-lib scales every sheet onto its paper and joins
 * them. WebKit's own print pagination slices the preview continuously and
 * drifts about 4 mm per page from the sheets. Where that path is missing
 * (Linux, macOS 10) the print path below runs. Two engine differences are
 * bridged on it:
 *
 * - Scale. Chromium prints a CSS pixel as 0.75 pt; WebKit lays a print job out
 *   1.25x wider than the paper and shrinks it, so a pixel prints as 0.8 pt.
 *   A print-only `html { zoom }` of 0.9375 makes the sheets land at Word's
 *   size. The renderer's own print scale (print-zoom.ts: the preview zoomed by
 *   the screen ratio, printed at its inverse) folds into the same zoom.
 * - Merging. Electron merges grouped exports and stamps the internal links
 *   with pdf-lib in the main process; here pdf-lib runs in the page and Rust
 *   only writes the finished bytes.
 */
import type { PdfInternalLink } from '../../../docs/src/shared/ipc'
import { bytesToBase64, FALL_THROUGH, type HandlerContext, type JsHandler } from './ipc-renderer'

/** CSS pixel to point ratio of Chromium (0.75) over WebKit's (0.8). */
export const WEBKIT_PRINT_ZOOM = 0.75 / 0.8

const STYLE_ID = 'dto-tauri-print-zoom'

/** The zoom the print job needs for the renderer's own print `scale`. */
export function printZoomFor(scale: unknown): number {
  const s = typeof scale === 'number' && Number.isFinite(scale) && scale > 0 ? scale : 1
  return WEBKIT_PRINT_ZOOM * s
}

/**
 * The style in place while a print job runs. Besides the zoom it renders every
 * preview sheet on screen: the sheets are `content-visibility: auto`, and
 * WebKit's print operation on macOS keeps the skipped (off-screen) ones
 * empty even though the print stylesheet asks for them.
 */
export function printStyleFor(scale: unknown): string {
  return (
    `.pv-page { content-visibility: visible !important; }\n` +
    `@media print { html { zoom: ${printZoomFor(scale)} !important; } }`
  )
}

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
export async function withPrintZoom<T>(
  doc: Document | undefined,
  scale: unknown,
  job: () => Promise<T>,
): Promise<T> {
  if (!doc) return job()
  doc.getElementById(STYLE_ID)?.remove()
  const style = doc.createElement('style')
  style.id = STYLE_ID
  style.textContent = printStyleFor(scale)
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

/** Paper size in points. */
export interface Paper {
  width: number
  height: number
}

const TWIPS_PER_POINT = 20

/** The paper of a `widthTwips`/`heightTwips` pair, or null when invalid. */
export function paperFromTwips(width: unknown, height: unknown): Paper | null {
  const w = Number(width) / TWIPS_PER_POINT
  const h = Number(height) / TWIPS_PER_POINT
  return Number.isFinite(w) && Number.isFinite(h) && w > 0 && h > 0 ? { width: w, height: h } : null
}

/** A4, for a print request that names no paper. */
export const A4: Paper = { width: 595.2756, height: 841.8898 }

const CAPTURE_STYLE_ID = 'dto-tauri-sheet-capture'

/**
 * While sheets are captured: every sheet rendered, and the document itself
 * as tall as its sheets, so page coordinates reach the last one.
 */
export const CAPTURE_STYLE =
  '.pv-page { content-visibility: visible !important; }\n' +
  '@media print { html, body { height: auto !important; overflow: visible !important; } }'

/**
 * The capture rectangles in page coordinates (CSS px): each sheet's own box,
 * its height taken from the paper so the scale onto the paper is uniform.
 */
export function sheetRects(doc: Document, paper: Paper): number[][] {
  const win = doc.defaultView
  const scrollX = win?.scrollX ?? 0
  const scrollY = win?.scrollY ?? 0
  return Array.from(doc.querySelectorAll<HTMLElement>('.pv-page'))
    .filter((sheet) => !sheet.classList.contains('pv-print-skip'))
    .map((sheet) => sheet.getBoundingClientRect())
    .filter((rect) => rect.width > 0 && rect.height > 0)
    .map((rect) => [
      rect.left + scrollX,
      rect.top + scrollY,
      rect.width,
      (rect.width * paper.height) / paper.width,
    ])
}

/** One PDF from one-page sheet PDFs, each scaled onto `paper`. */
export async function joinSheets(parts: Uint8Array[], paper: Paper): Promise<Uint8Array> {
  const { PDFDocument } = await import('pdf-lib')
  const joined = await PDFDocument.create()
  for (const bytes of parts) {
    const sheet = await PDFDocument.load(bytes)
    const [page] = await joined.copyPages(sheet, [0])
    const { width, height } = page.getSize()
    page.scale(paper.width / width, paper.height / height)
    joined.addPage(page)
  }
  return joined.save()
}

interface CaptureAnswer {
  ok?: boolean
  parts?: unknown
  error?: string
}

/**
 * The job's sheets as one PDF on `paper`, or null where this path is missing
 * and the print path has to run. A failed capture is an error.
 */
export async function captureSheets(
  context: HandlerContext,
  doc: Document | undefined,
  paper: Paper,
): Promise<Uint8Array | null> {
  if (!doc) return null
  const media = (await context.forwardInvoke('docs:sheets-media', [true])) as CaptureAnswer | null
  if (!media?.ok) return null
  doc.getElementById(CAPTURE_STYLE_ID)?.remove()
  const style = doc.createElement('style')
  style.id = CAPTURE_STYLE_ID
  style.textContent = CAPTURE_STYLE
  doc.head.appendChild(style)
  try {
    await nextFrame(doc.defaultView)
    await nextFrame(doc.defaultView)
    const rects = sheetRects(doc, paper)
    if (rects.length === 0) throw new Error('no sheets to export')
    const answer = (await context.forwardInvoke('docs:sheets-capture', [
      rects,
    ])) as CaptureAnswer | null
    const parts = answer?.parts
    if (!answer?.ok || !Array.isArray(parts) || parts.some((p) => typeof p !== 'string')) {
      throw new Error(answer?.error ?? 'sheet capture failed')
    }
    return await joinSheets((parts as string[]).map(base64ToBytes), paper)
  } finally {
    style.remove()
    await context.forwardInvoke('docs:sheets-media', [false])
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
    withPrintZoom(doc, scale, () =>
      context.forwardInvoke('docs:print-pdf-buffer', [w, h]),
    ) as Promise<PrintBuffer>

  /** The job as PDF bytes: sheet by sheet where possible, else printed. */
  const jobPdf = async (
    context: HandlerContext,
    w: unknown,
    h: unknown,
    scale: unknown,
  ): Promise<{ bytes?: Uint8Array; error?: string }> => {
    const paper = paperFromTwips(w, h)
    if (paper) {
      try {
        const bytes = await captureSheets(context, doc, paper)
        if (bytes) return { bytes }
      } catch (error) {
        return { error: String(error) }
      }
    }
    const printed = await printBuffer(context, w, h, scale)
    if (!printed?.ok || typeof printed.base64 !== 'string') {
      return { error: printed?.error ?? 'print failed' }
    }
    return { bytes: base64ToBytes(printed.base64) }
  }

  return {
    // (defaultName, pageWidthTwips, pageHeightTwips, outPath?, scale?, links?)
    'docs:export-pdf': async (context, args) => {
      const [defaultName, w, h, outPath, scale, links] = args
      const job = await jobPdf(context, w, h, scale)
      if (!job.bytes) return { ok: false, error: job.error }
      return writeMerged(context, defaultName, [job.bytes], outPath, links)
    },
    // (pageWidthTwips, pageHeightTwips, scale?)
    'docs:print-pdf-buffer': async (context, args) => {
      const job = await jobPdf(context, args[0], args[1], args[2])
      return job.bytes
        ? { ok: true, base64: bytesToBase64(job.bytes) }
        : { ok: false, error: job.error }
    },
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
    // (scale?, job?, paper?): the finished sheets in the system print panel,
    // else the window printed through WebKit's own pagination
    'docs:print': async (context, args) => {
      const given = args[2] as { widthTwips?: unknown; heightTwips?: unknown } | null | undefined
      const paper = paperFromTwips(given?.widthTwips, given?.heightTwips) ?? A4
      let bytes: Uint8Array | null
      try {
        bytes = await captureSheets(context, doc, paper)
      } catch (error) {
        return { ok: false, error: String(error) }
      }
      if (!bytes) {
        return withPrintZoom(doc, args[0], () => context.forwardInvoke('docs:print', args))
      }
      const printed = (await context.forwardInvoke('docs:print-pdf-document', [
        bytes,
        given ?? null,
      ])) as { ok?: boolean; unsupported?: boolean } | null
      if (printed?.unsupported) {
        return withPrintZoom(doc, args[0], () => context.forwardInvoke('docs:print', args))
      }
      return printed
    },
    // The editor claims a right-click in the document body from its own
    // contextmenu handler and draws its own menu. Electron then drops the
    // native menu in the main process; here the claimed event itself is
    // cancelled once it has bubbled past the editor, so WebKit's menu does not
    // open on top of the editor's.
    'docs:context-menu-claim': () => {
      claimContextMenu(doc)
      return null
    },
    'docs:context-menu-arm': () => {
      armContextMenuGuard(doc)
      return null
    },
  }
}

const guarded = new WeakSet<Document>()
const claimed = new WeakSet<Document>()

/**
 * The claim arrives synchronously while the contextmenu event is still being
 * dispatched (React handles it at its root), so a listener on the window, the
 * last stop of the bubbling event, sees the same event and cancels it.
 */
export function armContextMenuGuard(doc: Document | undefined): void {
  const win = doc?.defaultView
  if (!doc || !win || guarded.has(doc)) return
  guarded.add(doc)
  win.addEventListener('contextmenu', (event) => {
    if (!claimed.has(doc)) return
    claimed.delete(doc)
    event.preventDefault()
  })
}

export function claimContextMenu(doc: Document | undefined): void {
  if (!doc) return
  armContextMenuGuard(doc)
  claimed.add(doc)
  // a claim whose event never reaches the window must not cancel the next menu
  doc.defaultView?.setTimeout(() => claimed.delete(doc), 0)
}

export { FALL_THROUGH }
