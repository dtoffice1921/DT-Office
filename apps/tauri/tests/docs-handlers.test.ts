import { PDFDocument } from 'pdf-lib'
import { describe, expect, it, vi } from 'vitest'
import {
  base64ToBytes,
  createDocsHandlers,
  mergePdfParts,
  PRINT_STYLE,
  withPrintStyle,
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

async function onePagePdf(width: number): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  doc.addPage([width, 842])
  return doc.save()
}

describe('print style', () => {
  it('renders every sheet for the job, without a CSS zoom, and removes itself', async () => {
    let during = ''
    const answer = await withPrintStyle(document, async () => {
      during = document.getElementById('dto-tauri-print-style')?.textContent ?? ''
      return 7
    })
    expect(answer).toBe(7)
    expect(during).toBe(PRINT_STYLE)
    expect(during).toContain('.pv-page { content-visibility: visible !important; }')
    // a root zoom makes WebKit ignore the sheets' forced page breaks
    expect(during).not.toContain('zoom')
    expect(document.getElementById('dto-tauri-print-style')).toBeNull()
  })

  it('removes the style when the job fails', async () => {
    await expect(
      withPrintStyle(document, async () => {
        throw new Error('boom')
      }),
    ).rejects.toThrow('boom')
    expect(document.getElementById('dto-tauri-print-style')).toBeNull()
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

describe('docs handlers', () => {
  it('exports by printing the window and writing the bytes through Rust', async () => {
    const part = await onePagePdf(595)
    const ctx = context({ 'docs:print-pdf-buffer': { ok: true, base64: bytesToBase64(part) } })
    const handlers = createDocsHandlers(document)
    await handlers['docs:export-pdf'](ctx, ['a.pdf', 11906, 16838, '/tmp/a.pdf', 1.5, []])
    // the renderer's print scale goes to Rust, which sets the native scale
    expect(ctx.forwardInvoke).toHaveBeenNthCalledWith(
      1,
      'docs:print-pdf-buffer',
      [11906, 16838, 1.5],
    )
    const [channel, args] = ctx.forwardInvoke.mock.calls[1]
    expect(channel).toBe('docs:write-merged-pdf')
    expect(args[0]).toBe('a.pdf')
    expect(args[1]).toEqual(part)
    expect(args[2]).toBe('/tmp/a.pdf')
  })

  it('reports a failed print instead of writing a file', async () => {
    const ctx = context({ 'docs:print-pdf-buffer': { ok: false, error: 'no window' } })
    const answer = await createDocsHandlers(document)['docs:export-pdf'](ctx, ['a.pdf', 1, 1])
    expect(answer).toEqual({ ok: false, error: 'no window' })
    expect(ctx.forwardInvoke).toHaveBeenCalledTimes(1)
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
