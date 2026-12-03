const POINTS_PER_INCH = 72
const MATCH_TOLERANCE_PT = 2

export interface PaperSizeIn {
  readonly width: number
  readonly height: number
}

function pageTargetDimensionsPt(
  srcWidthPt: number,
  srcHeightPt: number,
  shortPt: number,
  longPt: number,
): { outW: number; outH: number } {
  return srcWidthPt > srcHeightPt ? { outW: longPt, outH: shortPt } : { outW: shortPt, outH: longPt }
}

/**
 * Fits PDF pages onto the target physical paper size anchored at the top-center
 * (only scaling down when needed, preserving each page's own orientation).
 *
 * CUPS / vendor PDF filters (such as Canon CAPT's `capdftopdl`) anchor a
 * shorter US Letter PDF (`612x792 pt`) at the bottom-left origin of an A4
 * sheet (`595x842 pt`), pushing the top margin down by ~25 mm. Re-boxing
 * mismatched Letter<->A4 pages at the top edge keeps top margins accurate on
 * A4 trays without changing the queue's PageSize or triggering tray mismatch.
 */
export async function fitPdfToPrinterPaperTopAligned(
  pdfBytes: Uint8Array,
  targetPaperIn: PaperSizeIn | null,
): Promise<Uint8Array> {
  if (!targetPaperIn || !(targetPaperIn.width > 0) || !(targetPaperIn.height > 0)) {
    return pdfBytes
  }
  const { PDFDocument } = await import('pdf-lib')
  const srcDoc = await PDFDocument.load(pdfBytes)
  const srcPages = srcDoc.getPages()
  if (srcPages.length === 0) return pdfBytes

  const shortPt = Math.min(targetPaperIn.width, targetPaperIn.height) * POINTS_PER_INCH
  const longPt = Math.max(targetPaperIn.width, targetPaperIn.height) * POINTS_PER_INCH

  const needsAdjustment = srcPages.some((p) => {
    const { width, height } = p.getSize()
    if (!(width > 0) || !(height > 0)) return false
    const { outW, outH } = pageTargetDimensionsPt(width, height, shortPt, longPt)
    return Math.abs(width - outW) > MATCH_TOLERANCE_PT || Math.abs(height - outH) > MATCH_TOLERANCE_PT
  })
  if (!needsAdjustment) return pdfBytes

  const outDoc = await PDFDocument.create()
  for (let i = 0; i < srcPages.length; i++) {
    const srcPage = srcPages[i]!
    const { width, height } = srcPage.getSize()
    if (!(width > 0) || !(height > 0)) {
      const [copied] = await outDoc.copyPages(srcDoc, [i])
      if (copied) outDoc.addPage(copied)
      continue
    }
    const { outW, outH } = pageTargetDimensionsPt(width, height, shortPt, longPt)
    if (Math.abs(width - outW) <= MATCH_TOLERANCE_PT && Math.abs(height - outH) <= MATCH_TOLERANCE_PT) {
      const [copied] = await outDoc.copyPages(srcDoc, [i])
      if (copied) outDoc.addPage(copied)
      continue
    }
    const embedded = await outDoc.embedPage(srcPage)
    const scale = Math.min(1, outW / width, outH / height)
    const drawW = width * scale
    const drawH = height * scale
    const x = (outW - drawW) / 2
    const y = outH - drawH
    const outPage = outDoc.addPage([outW, outH])
    outPage.drawPage(embedded, { x, y, width: drawW, height: drawH })
  }
  return outDoc.save()
}
