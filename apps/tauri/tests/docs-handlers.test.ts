import { PDFDocument } from 'pdf-lib'
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  A4,
  base64ToBytes,
  createDocsHandlers,
  joinSheets,
  mergePdfParts,
  paperFromTwips,
  printZoomFor,
  WEBKIT_PRINT_ZOOM,
  sheetRects,
  withPrintZoom,
} from '../src/compat/docs-handlers'
import { bytesToBase64, type HandlerContext } from '../src/compat/ipc-renderer'

function context(answers: Record<string, unknown> = {}) {
  return {
    forwardInvoke: vi.fn<HandlerContext['forwardInvoke']>(
      async (channel) => answers[channel] ?? null,
    ),
    forwardSend: vi.fn<HandlerContext['forwardSend']>(),
    emitLocal: vi.fn<HandlerContext['emitLocal']>(),
    docPath: () => '/Users/me/a.docx',
  } satisfies HandlerContext
}

async function onePagePdf(width: number, height = 842): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  doc.addPage([width, height])
  return doc.save()
}

/** Preview sheets at the given page-coordinate boxes (jsdom lays nothing out). */
function addSheets(boxes: Array<[number, number, number, number]>, skip: number[] = []) {
  const root = document.createElement('div')
  root.className = 'pagination-preview'
  boxes.forEach(([x, y, width, height], i) => {
    const sheet = document.createElement('div')
    sheet.className = skip.includes(i) ? 'pv-page pv-print-skip' : 'pv-page'
    sheet.getBoundingClientRect = () => new DOMRect(x, y, width, height)
    root.appendChild(sheet)
  })
  document.body.appendChild(root)
}

afterEach(() => {
  document.body.innerHTML = ''
})

describe('print zoom', () => {
  it('maps Chromium pixels onto WebKit print pixels', () => {
    expect(WEBKIT_PRINT_ZOOM).toBeCloseTo(0.9375)
    expect(printZoomFor(undefined)).toBeCloseTo(0.9375)
    expect(printZoomFor(2)).toBeCloseTo(1.875)
    expect(printZoomFor(-1)).toBeCloseTo(0.9375)
    expect(printZoomFor(Number.NaN)).toBeCloseTo(0.9375)
  })

  it('adds a print-only zoom for the job and removes it afterwards', async () => {
    let during = ''
    const answer = await withPrintZoom(document, 1, async () => {
      during = document.getElementById('dto-tauri-print-zoom')?.textContent ?? ''
      return 7
    })
    expect(answer).toBe(7)
    expect(during).toContain('@media print')
    expect(during).toContain('zoom: 0.9375')
    expect(during).toContain('.pv-page { content-visibility: visible !important; }')
    expect(document.getElementById('dto-tauri-print-zoom')).toBeNull()
  })

  it('removes the zoom when the job fails', async () => {
    await expect(
      withPrintZoom(document, 1, async () => {
        throw new Error('boom')
      }),
    ).rejects.toThrow('boom')
    expect(document.getElementById('dto-tauri-print-zoom')).toBeNull()
  })
})

describe('mergePdfParts', () => {
  it('passes a single part without links through untouched', async () => {
    const part = await onePagePdf(595)
    await expect(mergePdfParts([part], [])).resolves.toBe(part)
  })

  it('joins the pages of several parts in order', async () => {
    const merged = await mergePdfParts([await onePagePdf(595), await onePagePdf(612)], null)
    const doc = await PDFDocument.load(merged)
    expect(doc.getPages().map((p) => Math.round(p.getWidth()))).toEqual([595, 612])
  })
})

describe('sheet by sheet', () => {
  it('reads the paper from twips', () => {
    expect(paperFromTwips(11906, 16838)).toEqual({ width: 595.3, height: 841.9 })
    expect(paperFromTwips(0, 16838)).toBeNull()
    expect(paperFromTwips('x', 1)).toBeNull()
  })

  it('takes each sheet that prints, its height from the paper', () => {
    addSheets(
      [
        [10, 0, 794, 1121],
        [10, 1121, 794, 1121],
        [10, 2242, 794, 1121],
      ],
      [1],
    )
    const rects = sheetRects(document, A4)
    expect(rects).toHaveLength(2)
    expect(rects[0][0]).toBe(10)
    expect(rects[1][1]).toBe(2242)
    expect(rects[0][3]).toBeCloseTo((794 * A4.height) / A4.width)
  })

  it('scales every sheet onto the paper and keeps the order', async () => {
    const joined = await joinSheets([await onePagePdf(794, 1123), await onePagePdf(1588, 2246)], A4)
    const doc = await PDFDocument.load(joined)
    expect(doc.getPageCount()).toBe(2)
    for (const page of doc.getPages()) {
      expect(page.getWidth()).toBeCloseTo(A4.width, 1)
      expect(page.getHeight()).toBeCloseTo(A4.height, 1)
    }
  })
})

describe('docs handlers', () => {
  it('exports the sheets captured one by one, then puts the screen media back', async () => {
    addSheets([
      [0, 0, 794, 1123],
      [0, 1123, 794, 1123],
    ])
    const sheet = bytesToBase64(await onePagePdf(794, 1123))
    const ctx = context({
      'docs:sheets-media': { ok: true },
      'docs:sheets-capture': { ok: true, parts: [sheet, sheet] },
      'docs:write-merged-pdf': { ok: true, path: '/tmp/a.pdf' },
    })
    const answer = await createDocsHandlers(document)['docs:export-pdf'](ctx, [
      'a.pdf',
      11906,
      16838,
      '/tmp/a.pdf',
      1,
      [],
    ])
    expect(answer).toEqual({ ok: true, path: '/tmp/a.pdf' })
    const channels = ctx.forwardInvoke.mock.calls.map(([channel]) => channel)
    expect(channels).toEqual([
      'docs:sheets-media',
      'docs:sheets-capture',
      'docs:sheets-media',
      'docs:write-merged-pdf',
    ])
    expect(ctx.forwardInvoke.mock.calls[0][1]).toEqual([true])
    expect(ctx.forwardInvoke.mock.calls[2][1]).toEqual([false])
    expect((ctx.forwardInvoke.mock.calls[1][1][0] as number[][]).length).toBe(2)
    const written = await PDFDocument.load(ctx.forwardInvoke.mock.calls[3][1][1] as Uint8Array)
    expect(written.getPageCount()).toBe(2)
    expect(written.getPage(0).getWidth()).toBeCloseTo(595.3, 1)
    expect(document.getElementById('dto-tauri-sheet-capture')).toBeNull()
  })

  it('reports a failed capture and still puts the screen media back', async () => {
    addSheets([[0, 0, 794, 1123]])
    const ctx = context({
      'docs:sheets-media': { ok: true },
      'docs:sheets-capture': { ok: false, error: 'boom' },
    })
    const answer = await createDocsHandlers(document)['docs:export-pdf'](ctx, [
      'a.pdf',
      11906,
      16838,
    ])
    expect(answer).toEqual({ ok: false, error: 'Error: boom' })
    expect(ctx.forwardInvoke).toHaveBeenLastCalledWith('docs:sheets-media', [false])
  })

  it('prints the window where sheet capture is missing', async () => {
    const part = await onePagePdf(595)
    const ctx = context({
      'docs:sheets-media': { ok: false, unsupported: true },
      'docs:print-pdf-buffer': { ok: true, base64: bytesToBase64(part) },
    })
    const handlers = createDocsHandlers(document)
    await handlers['docs:export-pdf'](ctx, ['a.pdf', 11906, 16838, '/tmp/a.pdf', 1, []])
    expect(ctx.forwardInvoke).toHaveBeenNthCalledWith(2, 'docs:print-pdf-buffer', [11906, 16838])
    const [channel, args] = ctx.forwardInvoke.mock.calls[2]
    expect(channel).toBe('docs:write-merged-pdf')
    expect(args[0]).toBe('a.pdf')
    expect(args[1]).toEqual(part)
    expect(args[2]).toBe('/tmp/a.pdf')
  })

  it('reports a failed print instead of writing a file', async () => {
    const ctx = context({ 'docs:print-pdf-buffer': { ok: false, error: 'no window' } })
    const answer = await createDocsHandlers(document)['docs:export-pdf'](ctx, ['a.pdf', 1, 1])
    expect(answer).toEqual({ ok: false, error: 'no window' })
    expect(ctx.forwardInvoke).toHaveBeenLastCalledWith('docs:print-pdf-buffer', [1, 1])
  })

  it('prints the captured sheets through the system panel', async () => {
    addSheets([[0, 0, 794, 1123]])
    const ctx = context({
      'docs:sheets-media': { ok: true },
      'docs:sheets-capture': { ok: true, parts: [bytesToBase64(await onePagePdf(794, 1123))] },
      'docs:print-pdf-document': { ok: true },
    })
    const paper = { widthTwips: 11906, heightTwips: 16838 }
    const answer = await createDocsHandlers(document)['docs:print'](ctx, [1, 'printer', paper])
    expect(answer).toEqual({ ok: true })
    const [channel, args] = ctx.forwardInvoke.mock.calls[3]
    expect(channel).toBe('docs:print-pdf-document')
    expect(args[1]).toEqual(paper)
    expect((await PDFDocument.load(args[0] as Uint8Array)).getPageCount()).toBe(1)
  })

  it('prints the window itself where sheet capture is missing', async () => {
    const ctx = context({ 'docs:print': { ok: true } })
    const answer = await createDocsHandlers(document)['docs:print'](ctx, [1])
    expect(answer).toEqual({ ok: true })
    expect(ctx.forwardInvoke).toHaveBeenLastCalledWith('docs:print', [1])
  })

  it('rejects a merged save without base64 parts', async () => {
    const ctx = context()
    const answer = await createDocsHandlers(document)['docs:save-merged-pdf'](ctx, ['a.pdf', [1]])
    expect(answer).toEqual({ ok: false, error: 'docs: bad export request' })
  })

  it('decodes base64 back to the same bytes', () => {
    const bytes = new Uint8Array([0, 1, 254, 255])
    expect(base64ToBytes(bytesToBase64(bytes))).toEqual(bytes)
  })
})

describe('context menu claim', () => {
  it('cancels only the contextmenu event the editor claimed', async () => {
    const handlers = createDocsHandlers(document)
    const ctx = context()
    handlers['docs:context-menu-arm']!(ctx, [])
    const target = document.createElement('div')
    document.body.appendChild(target)
    target.addEventListener('contextmenu', () => {
      handlers['docs:context-menu-claim']!(ctx, [1])
    })
    const claimed = new MouseEvent('contextmenu', { bubbles: true, cancelable: true })
    target.dispatchEvent(claimed)
    expect(claimed.defaultPrevented).toBe(true)

    // a right-click the editor leaves alone keeps the native menu
    const other = document.createElement('div')
    document.body.appendChild(other)
    const plain = new MouseEvent('contextmenu', { bubbles: true, cancelable: true })
    other.dispatchEvent(plain)
    expect(plain.defaultPrevented).toBe(false)
  })

  it('drops a claim whose event never arrives', async () => {
    const handlers = createDocsHandlers(document)
    handlers['docs:context-menu-claim']!(context(), [2])
    await new Promise((r) => setTimeout(r, 5))
    const later = new MouseEvent('contextmenu', { bubbles: true, cancelable: true })
    document.body.dispatchEvent(later)
    expect(later.defaultPrevented).toBe(false)
  })
})
