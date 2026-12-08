import { test, expect } from '@playwright/test'
import { chromium } from 'playwright-core'
import { createServer, type IncomingMessage, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { existsSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo } from './helpers'

async function generateFourPageMathTablePdf(outPath: string): Promise<void> {
  const browser = await chromium.launch({ headless: true })
  try {
    const page = await browser.newPage()
    const html = `<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<style>
  @page { size: A4; margin: 18mm; }
  body { font-family: "Times New Roman", serif; font-size: 13pt; line-height: 1.45; color: #111; }
  .page { page-break-after: always; }
  .page:last-child { page-break-after: auto; }
  h2 { font-size: 15pt; margin: 0 0 10px; }
  .math { font-style: italic; margin: 6px 0; }
  table { border-collapse: collapse; width: 100%; margin: 10px 0; }
  th, td { border: 1px solid #333; padding: 6px 8px; text-align: center; }
  th { background: #eef2ff; }
</style>
</head>
<body>
  <div class="page">
    <h2>SỞ GD&amp;ĐT HÀ NỘI — ĐỀ KIỂM TRA TOÁN - LÝ (TRANG 1/4)</h2>
    <p><strong>Câu 1.</strong> Tính tích phân xác định sau:</p>
    <p class="math">I = ∫₀¹ (x² + √(x + 1)) / (x + 2) dx = ln(3) - 1/2</p>
    <p>A. I = 1/2 &nbsp;&nbsp; B. I = ln(3) - 1/2 &nbsp;&nbsp; C. I = π/4 &nbsp;&nbsp; D. I = √2</p>
    <table>
      <tr><th>t (s)</th><th>0</th><th>2</th><th>4</th><th>6</th></tr>
      <tr><td>v (m/s)</td><td>0</td><td>4,5</td><td>9,0</td><td>13,5</td></tr>
    </table>
  </div>
  <div class="page">
    <h2>PHẦN II — TRANG 2/4</h2>
    <p><strong>Câu 2.</strong> Cho mạch điện xoay chiều có tổng trở Z = √(R² + (ωL - 1/(ωC))²).</p>
    <p>a) Cường độ dòng điện hiệu dụng I = U / Z.</p>
    <p>b) Khi cộng hưởng ω = 1/√(LC) thì cos φ = 1.</p>
  </div>
  <div class="page">
    <h2>PHẦN III — TRANG 3/4</h2>
    <p><strong>Câu 3.</strong> Giải phương trình nghiệm thực x² - 5x + 6 = 0 với Δ = b² - 4ac = 1.</p>
    <table>
      <tr><th>Nghiệm</th><th>x₁</th><th>x₂</th></tr>
      <tr><td>Giá trị</td><td>2</td><td>3</td></tr>
    </table>
  </div>
  <div class="page">
    <h2>PHẦN IV — TRANG 4/4</h2>
    <p><strong>Câu 4.</strong> Một con lắc lò xo có cơ năng W = ½ k A². Tính biên độ dao động A khi W = 0,08 J và k = 100 N/m.</p>
  </div>
</body>
</html>`
    await page.setContent(html, { waitUntil: 'load' })
    await page.pdf({ path: outPath, format: 'A4', printBackground: true })
  } finally {
    await browser.close()
  }
}

function makeGeminiPagePayload(pageNum: number) {
  return {
    candidates: [
      {
        content: {
          parts: [
            {
              text: JSON.stringify({
                header_lines: pageNum === 1 ? ['SỞ GD&ĐT HÀ NỘI — ĐỀ KIỂM TRA'] : [],
                section_headers: [`PHẦN ${pageNum}`],
                questions: [
                  {
                    part_type: 'PART_1',
                    question_label: `Câu ${pageNum}`,
                    stem_text: `Nội dung câu ${pageNum} với công thức $I = \\int_0^1 \\frac{x^2}{x+2}\\,dx$`,
                    options: ['1/2', '\\ln 3 - 1/2', '\\pi/4', '\\sqrt{2}'],
                    sub_statements: [],
                    data_table:
                      pageNum === 1
                        ? {
                            caption: 'Bảng số liệu thí nghiệm',
                            rows: [
                              [
                                {
                                  text: 't (s)',
                                  rowspan: 1,
                                  colspan: 1,
                                  is_header: true,
                                  align: 'center',
                                },
                                {
                                  text: '0',
                                  rowspan: 1,
                                  colspan: 1,
                                  is_header: true,
                                  align: 'center',
                                },
                                {
                                  text: '2',
                                  rowspan: 1,
                                  colspan: 1,
                                  is_header: true,
                                  align: 'center',
                                },
                              ],
                              [
                                {
                                  text: 'v (m/s)',
                                  rowspan: 1,
                                  colspan: 1,
                                  is_header: false,
                                  align: 'center',
                                },
                                {
                                  text: '0',
                                  rowspan: 1,
                                  colspan: 1,
                                  is_header: false,
                                  align: 'center',
                                },
                                {
                                  text: '4,5',
                                  rowspan: 1,
                                  colspan: 1,
                                  is_header: false,
                                  align: 'center',
                                },
                              ],
                            ],
                          }
                        : null,
                    has_image: false,
                    image_bbox: null,
                    image_position: 'CENTER_BELOW',
                  },
                ],
              }),
            },
          ],
        },
      },
    ],
  }
}

interface RecordedGeminiReq {
  url: string
  headers: IncomingMessage['headers']
  body: {
    generationConfig?: {
      temperature?: number
      maxOutputTokens?: number
      thinkingConfig?: { thinkingLevel?: string; thinkingBudget?: number }
    }
  }
  aborted: boolean
}

async function readBody(req: IncomingMessage): Promise<string> {
  const chunks: Buffer[] = []
  for await (const chunk of req) chunks.push(chunk as Buffer)
  return Buffer.concat(chunks).toString('utf8')
}

async function startMockGeminiServer(
  handler: (
    req: IncomingMessage,
    bodyText: string,
    callIndex: number,
    record: RecordedGeminiReq,
  ) => Promise<{ status: number; json?: unknown; hangMs?: number }>,
): Promise<{ server: Server; port: number; requests: RecordedGeminiReq[] }> {
  const requests: RecordedGeminiReq[] = []
  let seq = 0
  const server = createServer(async (req, res) => {
    seq += 1
    const idx = seq
    const bodyText = await readBody(req)
    let parsedBody: RecordedGeminiReq['body'] = {}
    try {
      parsedBody = JSON.parse(bodyText) as RecordedGeminiReq['body']
    } catch {
      /* ignore */
    }
    const rec: RecordedGeminiReq = {
      url: req.url || '',
      headers: req.headers,
      body: parsedBody,
      aborted: false,
    }
    requests.push(rec)
    res.on('close', () => {
      if (!res.writableEnded) rec.aborted = true
    })

    const decision = await handler(req, bodyText, idx, rec)
    if (decision.hangMs && decision.hangMs > 0) {
      await new Promise<void>((resolve) => {
        const timer = setTimeout(resolve, decision.hangMs)
        res.on('close', () => {
          clearTimeout(timer)
          if (!res.writableEnded) rec.aborted = true
          resolve()
        })
      })
      if (req.destroyed || res.writableEnded) return
    }
    res.writeHead(decision.status, { 'content-type': 'application/json' })
    res.end(JSON.stringify(decision.json ?? {}))
  })
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', () => resolve()))
  return { server, port: (server.address() as AddressInfo).port, requests }
}

async function redirectMainGeminiFetch(
  app: import('@playwright/test').ElectronApplication,
  port: number,
): Promise<void> {
  await app.evaluate((_mods, targetPort) => {
    const g = globalThis as unknown as {
      __origFetchForPdf2wTest?: typeof globalThis.fetch
    }
    if (!g.__origFetchForPdf2wTest) {
      g.__origFetchForPdf2wTest = globalThis.fetch.bind(globalThis)
    }
    const orig = g.__origFetchForPdf2wTest
    globalThis.fetch = (input: RequestInfo | URL, init?: RequestInit) => {
      const rawUrl =
        typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url
      const rewritten = rawUrl.replace(
        /^https:\/\/generativelanguage\.googleapis\.com/i,
        `http://127.0.0.1:${targetPort}`,
      )
      return orig(rewritten, init)
    }
  }, port)
}

async function preparePdf2wCloudMode(
  page: import('@playwright/test').Page,
  pdfPath: string,
): Promise<void> {
  await page.getByRole('button', { name: 'Chuyển đổi Pdf2w', exact: true }).click()
  await expect(page.locator('.pdf2w-dropzone')).toBeVisible()

  await page.evaluate(() => {
    let input = document.getElementById('e2e-pdf2w-cloud-file') as HTMLInputElement | null
    if (!input) {
      input = document.createElement('input')
      input.type = 'file'
      input.id = 'e2e-pdf2w-cloud-file'
      input.style.display = 'none'
      document.body.appendChild(input)
    }
  })
  await page.locator('#e2e-pdf2w-cloud-file').setInputFiles([pdfPath])
  await page.evaluate(() => {
    const input = document.getElementById('e2e-pdf2w-cloud-file') as HTMLInputElement
    const dt = new DataTransfer()
    for (const f of Array.from(input.files ?? [])) dt.items.add(f)
    const dropzone = document.querySelector('.pdf2w-dropzone')!
    dropzone.dispatchEvent(
      new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt }),
    )
  })
  await expect(page.locator('.pdf2w-selected-file-name')).toBeVisible()
  await page.getByLabel(/Google Gemini AI/i).check()
}

test.describe('Pdf2w Gemini Vision resilience, model picker & per-page retry (Bug 2)', () => {
  let dir: string
  let samplePdfPath: string

  test.beforeAll(async () => {
    dir = realpathSync(mkdtempSync(join(tmpdir(), 'dtoffice-e2e-pdf2w-gem-')))
    samplePdfPath = join(dir, 'sample-4pages-math.pdf')
    await generateFourPageMathTablePdf(samplePdfPath)
  })

  test.afterAll(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  test('shows model selector (non-argon default), live elapsed seconds timer, and bounded timeout on hang', async () => {
    test.setTimeout(60_000)
    const mock = await startMockGeminiServer(async () => ({
      status: 200,
      hangMs: 12_000,
      json: makeGeminiPagePayload(1),
    }))
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'pdf2w-gemini-resilience',
      env: {
        GEMINI_API_KEY: 'stub-e2e-key',
        DTOFFICE_PDF2W_TIMEOUT_MS: '1800',
      },
    })
    const { app, page } = launched
    try {
      await redirectMainGeminiFetch(app, mock.port)
      await preparePdf2wCloudMode(page, samplePdfPath)

      const modelSelect = page.locator('[data-testid="pdf2w-model-select"]')
      await expect(modelSelect).toBeVisible()
      const defaultVal = await modelSelect.inputValue()
      expect(defaultVal).not.toBe('gemini-4-argon')
      expect(defaultVal.length).toBeGreaterThan(0)

      await page.getByRole('button', { name: /BẮT ĐẦU CHUYỂN ĐỔI SANG WORD/i }).click()

      // Must show live elapsed timer in Vietnamese during Trang 1/4 wait
      await expect(page.locator('.pdf2w-status-text')).toContainText(/Trang 1\/4.*đã \d+ giây/i, {
        timeout: 8_000,
      })
      // Must fail/finish within bounded time rather than hanging 90s-450s
      await expect(page.locator('.pdf2w-btn-retry-page').first()).toBeVisible({ timeout: 25_000 })

      expect(mock.requests.length).toBeGreaterThanOrEqual(1)
      const firstGenCfg = mock.requests[0].body.generationConfig
      expect(firstGenCfg?.maxOutputTokens).toBeGreaterThanOrEqual(32_768)
      expect(firstGenCfg?.thinkingConfig?.thinkingLevel).toBe('low')
      expect(firstGenCfg?.thinkingConfig?.thinkingBudget).toBeUndefined()
      expect(firstGenCfg?.temperature).toBeUndefined()
    } finally {
      await closeAndSaveVideo(launched, 'pdf2w-gemini-hang')
      mock.server.close()
    }
  })

  test('cancels in-flight hanging Gemini request immediately when clicking Cancel', async () => {
    test.setTimeout(45_000)
    const mock = await startMockGeminiServer(async () => ({
      status: 200,
      hangMs: 30_000,
      json: makeGeminiPagePayload(1),
    }))
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'pdf2w-gemini-resilience',
      env: {
        GEMINI_API_KEY: 'stub-e2e-key',
        DTOFFICE_PDF2W_TIMEOUT_MS: '25000',
      },
    })
    const { app, page } = launched
    try {
      await redirectMainGeminiFetch(app, mock.port)
      await preparePdf2wCloudMode(page, samplePdfPath)
      await page.getByRole('button', { name: /BẮT ĐẦU CHUYỂN ĐỔI SANG WORD/i }).click()

      // Wait until the request is genuinely in-flight & waiting on Gemini
      await expect(page.locator('.pdf2w-status-text')).toContainText(/đang chờ Gemini/i, {
        timeout: 10_000,
      })
      await expect.poll(() => mock.requests.length, { timeout: 5_000 }).toBeGreaterThanOrEqual(1)

      const cancelBtn = page.getByRole('button', { name: /Hủy/i })
      await expect(cancelBtn).toBeVisible()
      const startCancel = Date.now()
      await cancelBtn.click()
      await expect(page.locator('.pdf2w-status-text')).toContainText(/đã được hủy|Đã hủy/i, {
        timeout: 4_000,
      })
      expect(Date.now() - startCancel).toBeLessThan(4_000)
      await expect.poll(() => mock.requests.some((r) => r.aborted), { timeout: 3_000 }).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'pdf2w-gemini-cancel')
      mock.server.close()
    }
  })

  test('retries transient 503/429 and supports single-page retry preserving pages 1,3,4 when page 2 fails', async () => {
    test.setTimeout(60_000)
    let page2FailEnabled = true
    let page1Attempts = 0
    let page2Attempts = 0
    const mock = await startMockGeminiServer(async (_req, bodyText) => {
      // Discriminate requests in order across our 4-page flow; we track page via attempt counts
      // Page 1 gets transient 503 then 429 then 200.
      if (page1Attempts < 2) {
        page1Attempts += 1
        return {
          status: page1Attempts === 1 ? 503 : 429,
          json: { error: { message: 'Temporary overload' } },
        }
      }
      if (page1Attempts === 2) {
        page1Attempts += 1
        return { status: 200, json: makeGeminiPagePayload(1) }
      }
      if (page2FailEnabled && page2Attempts < 3) {
        page2Attempts += 1
        return { status: 503, json: { error: { message: 'Model busy on page 2' } } }
      }
      if (bodyText && !page2FailEnabled) {
        return { status: 200, json: makeGeminiPagePayload(2) }
      }
      // Pages 3 and 4 succeed immediately
      const completedAfterP2 = mock.requests.length
      return { status: 200, json: makeGeminiPagePayload(completedAfterP2 <= 7 ? 3 : 4) }
    })

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'pdf2w-gemini-resilience',
      env: {
        GEMINI_API_KEY: 'stub-e2e-key',
        DTOFFICE_PDF2W_TIMEOUT_MS: '5000',
      },
    })
    const { app, page } = launched
    try {
      await redirectMainGeminiFetch(app, mock.port)
      await preparePdf2wCloudMode(page, samplePdfPath)

      // Choose explicit model from dropdown
      const modelSelect = page.locator('[data-testid="pdf2w-model-select"]')
      await expect(modelSelect).toBeVisible()
      const options = await modelSelect.locator('option').allInnerTexts()
      expect(options.length).toBeGreaterThanOrEqual(2)
      await modelSelect.selectOption('gemini-4-neon')

      await page.getByRole('button', { name: /BẮT ĐẦU CHUYỂN ĐỔI SANG WORD/i }).click()

      // Wait until completion reports partial success + Retry Page 2 button
      const retryPage2Btn = page.locator('[data-testid="pdf2w-retry-page-2"]')
      await expect(retryPage2Btn).toBeVisible({ timeout: 25_000 })
      expect(mock.requests.every((r) => r.url.includes('/models/gemini-4-neon:'))).toBe(true)

      // Now fix mock for Page 2 and click Retry Page 2
      page2FailEnabled = false
      await retryPage2Btn.click()

      await expect(page.locator('.pdf2w-status-text')).toContainText(/thành công/i, {
        timeout: 15_000,
      })
      await expect(page.locator('[data-testid="pdf2w-retry-page-2"]')).toHaveCount(0)

      // Verify generated .docx exists and has questions from pages including Câu 1 and Câu 2
      const outPath = join(dir, 'sample-4pages-math_Word.docx')
      expect(existsSync(outPath)).toBe(true)
      const zip = await JSZip.loadAsync(readFileSync(outPath))
      const docXml = await zip.file('word/document.xml')!.async('string')
      expect(docXml).toContain('Câu 1')
      expect(docXml).toContain('Câu 2')
      expect(docXml).toContain('Câu 3')
      expect(docXml).toContain('Câu 4')
    } finally {
      await closeAndSaveVideo(launched, 'pdf2w-gemini-retry')
      mock.server.close()
    }
  })
})
