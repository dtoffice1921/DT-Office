import { fileURLToPath } from 'node:url'
import { describe, expect, it, vi } from 'vitest'

vi.mock('electron', () => ({
  app: {
    getPath: vi.fn(() => '/tmp'),
    isPackaged: false,
  },
  BrowserWindow: vi.fn(),
  clipboard: {
    readText: vi.fn(() => ''),
    writeText: vi.fn(),
  },
  dialog: {
    showSaveDialog: vi.fn(),
    showOpenDialog: vi.fn(),
    showMessageBox: vi.fn(),
    showErrorBox: vi.fn(),
  },
  ipcMain: {
    handle: vi.fn(),
    on: vi.fn(),
  },
}))

const PLAIN_SAMPLE_PDF = fileURLToPath(
  new URL('../../pdf/tests/fixtures/plain-sample.pdf', import.meta.url),
)

describe('PDF2W Local OCR & Conversion Service', () => {
  it('returns an error when pdf path does not exist', async () => {
    const { convertPdfLocally } = await import('../src/main/pdf2w-service')
    const result = await convertPdfLocally('/path/to/non_existent_file.pdf', () => {})
    expect(result.ok).toBe(false)
    expect(result.error).toContain('Không tìm thấy tệp PDF')
  })

  it('respects abort signal before conversion starts', async () => {
    const { convertPdfLocally } = await import('../src/main/pdf2w-service')
    const controller = new AbortController()
    controller.abort()

    const result = await convertPdfLocally(PLAIN_SAMPLE_PDF, () => {}, controller.signal)
    expect(result.ok).toBe(false)
    expect(result.cancelled).toBe(true)
  })

  it('converts a local PDF and returns docxBytes and pageResults', async () => {
    const { convertPdfLocally } = await import('../src/main/pdf2w-service')
    const progressEvents: Array<{ pageIndex: number; totalPages: number; message: string }> = []

    const result = await convertPdfLocally(
      PLAIN_SAMPLE_PDF,
      (ev) => {
        progressEvents.push(ev)
      },
    )

    expect(result.ok).toBe(true)
    expect(result.docxBytes).toBeDefined()
    expect(result.docxBytes!.length).toBeGreaterThan(100)
    expect(result.modelUsed).toContain('Cục bộ')
    expect(result.pageResults).toBeDefined()
    expect(result.pageResults!.length).toBeGreaterThan(0)
    expect(progressEvents.length).toBeGreaterThan(0)
  })

  it('detects hierarchical headings in OCR synthesis and applies bold font weight', async () => {
    const { ocrLinesToChars } = await import('../../../packages/pdf2docx/src/ocr')

    const lines = [
      {
        text: 'I. MỤC ĐÍCH, YÊU CẦU',
        confidence: 0.98,
        box: { x0: 0.1, y0: 0.8, x1: 0.5, y1: 0.82 },
      },
      {
        text: '1. Đối tượng tham gia cuộc thi',
        confidence: 0.95,
        box: { x0: 0.1, y0: 0.7, x1: 0.6, y1: 0.72 },
      },
      {
        text: 'a) Về phía ban tổ chức và đơn vị chủ trì',
        confidence: 0.95,
        box: { x0: 0.1, y0: 0.6, x1: 0.7, y1: 0.62 },
      },
      {
        text: 'Đây là đoạn văn bản nội dung thông thường trong kế hoạch.',
        confidence: 0.95,
        box: { x0: 0.1, y0: 0.5, x1: 0.8, y1: 0.52 },
      },
    ]

    const chars = ocrLinesToChars(lines, 612, 792)
    expect(chars.length).toBeGreaterThan(0)

    // Roman heading "I." chars should be bold (fontWeight 700)
    const romanChars = chars.filter((c) => (c.text === 'M' || c.text === 'Ụ' || c.text === 'C') && c.originY > 600)
    expect(romanChars.length).toBeGreaterThan(0)
    for (const c of romanChars) {
      expect(c.fontWeight).toBe(700)
    }

    // Number heading "1." chars should be bold (fontWeight 700)
    const numChars = chars.filter((c) => (c.text === 't' || c.text === 'ư' || c.text === 'ợ') && c.originY > 500 && c.originY < 600)
    expect(numChars.length).toBeGreaterThan(0)
    for (const c of numChars) {
      expect(c.fontWeight).toBe(700)
    }

    // Letter heading "a)" chars should be bold (fontWeight 700)
    const letterChars = chars.filter((c) => (c.text === 'a' || c.text === ')') && c.originY > 400 && c.originY < 500)
    expect(letterChars.length).toBeGreaterThan(0)
    for (const c of letterChars) {
      expect(c.fontWeight).toBe(700)
    }

    // Body paragraph chars should have normal weight (400)
    const bodyChars = chars.filter((c) => c.originY < 450)
    expect(bodyChars.length).toBeGreaterThan(0)
    for (const c of bodyChars) {
      expect(c.fontWeight).toBe(400)
    }
  })
})
