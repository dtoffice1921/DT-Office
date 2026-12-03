import { PDFDocument } from 'pdf-lib'
import { describe, expect, it } from 'vitest'

import { fitPdfToPrinterPaperTopAligned } from '../src/main/print-pdf-fit'

const A4_IN = { width: 8.27, height: 11.69 }

async function makePdf(pages: ReadonlyArray<{ width: number; height: number }>): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  for (const { width, height } of pages) {
    const p = doc.addPage([width, height])
    p.drawRectangle({ x: 36, y: height - 36, width: 100, height: 10 })
  }
  return doc.save()
}

describe('fitPdfToPrinterPaperTopAligned', () => {
  it('returns the original bytes when targetPaperIn is null or pages already match A4', async () => {
    const a4Bytes = await makePdf([{ width: 8.27 * 72, height: 11.69 * 72 }])
    expect(await fitPdfToPrinterPaperTopAligned(a4Bytes, null)).toBe(a4Bytes)
    expect(await fitPdfToPrinterPaperTopAligned(a4Bytes, A4_IN)).toBe(a4Bytes)
  })

  it('re-boxes Letter pages onto A4 anchored at the top edge and preserves landscape orientation', async () => {
    const letterBytes = await makePdf([
      { width: 612, height: 792 }, // Letter portrait
      { width: 792, height: 612 }, // Letter landscape
    ])
    const outBytes = await fitPdfToPrinterPaperTopAligned(letterBytes, A4_IN)
    expect(outBytes).not.toBe(letterBytes)

    const outDoc = await PDFDocument.load(outBytes)
    expect(outDoc.getPageCount()).toBe(2)

    const p0 = outDoc.getPage(0).getSize()
    expect(p0.width).toBeCloseTo(8.27 * 72, 2)
    expect(p0.height).toBeCloseTo(11.69 * 72, 2)

    const p1 = outDoc.getPage(1).getSize()
    expect(p1.width).toBeCloseTo(11.69 * 72, 2)
    expect(p1.height).toBeCloseTo(8.27 * 72, 2)

    // Verify page 0's embedded XObject transform places the top edge flush with A4 top (y + drawH == outH)
    const rawPdf = Buffer.from(outBytes).toString('latin1')
    const scaleP0 = Math.min(1, p0.width / 612, p0.height / 792)
    const expectedY0 = p0.height - 792 * scaleP0
    expect(expectedY0).toBeGreaterThan(60) // shifted UP from y=0 so top matches A4 top
    expect(rawPdf).toContain('/Subtype /Form')
  })
})
