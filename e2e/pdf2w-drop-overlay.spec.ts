import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'

function minimalPdfBytes(label: string): Buffer {
  const content = `BT /F1 18 Tf 72 700 Td (${label}) Tj ET`
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [4 0 R] /Count 1 >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 3 0 R >> >> >>',
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
  ]
  const chunks = ['%PDF-1.4\n']
  const offsets = [0]
  let offset = Buffer.byteLength(chunks[0], 'utf8')
  objects.forEach((body, idx) => {
    const obj = `${idx + 1} 0 obj\n${body}\nendobj\n`
    offsets.push(offset)
    chunks.push(obj)
    offset += Buffer.byteLength(obj, 'utf8')
  })
  const xrefPos = offset
  chunks.push(`xref\n0 ${offsets.length}\n0000000000 65535 f \n`)
  for (let i = 1; i < offsets.length; i++) {
    chunks.push(`${String(offsets[i]).padStart(10, '0')} 00000 n \n`)
  }
  chunks.push(`trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`)
  return Buffer.from(chunks.join(''), 'utf8')
}

async function openPdf2wTab(page: import('@playwright/test').Page): Promise<void> {
  // Sidebar item stays localized in Vietnamese in Home ("Chuyển đổi Pdf2w")
  await page.getByRole('button', { name: 'Chuyển đổi Pdf2w', exact: true }).click()
  await expect(page.locator('.pdf2w-dropzone')).toBeVisible()
}

async function attachTempPdfInput(
  page: import('@playwright/test').Page,
  pdfPath: string,
): Promise<void> {
  await page.evaluate(() => {
    let input = document.getElementById('e2e-pdf2w-file') as HTMLInputElement | null
    if (!input) {
      input = document.createElement('input')
      input.type = 'file'
      input.id = 'e2e-pdf2w-file'
      input.style.display = 'none'
      document.body.appendChild(input)
    }
  })
  await page.locator('#e2e-pdf2w-file').setInputFiles([pdfPath])
}

test.describe('Pdf2w Drop-to-Open overlay lifecycle (Bug 1)', () => {
  let dir: string
  let pdfPath: string
  let missingPdfPath: string

  test.beforeEach(() => {
    dir = realpathSync(mkdtempSync(join(tmpdir(), 'dtoffice-e2e-pdf2w-drop-')))
    pdfPath = join(dir, 'sample-drop.pdf')
    missingPdfPath = join(dir, 'deleted-drop.pdf')
    writeFileSync(pdfPath, minimalPdfBytes('Sample Drop'))
    writeFileSync(missingPdfPath, minimalPdfBytes('Deleted Drop'))
  })

  test.afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  test('clears overlay after dropping real PDF onto Pdf2w dropzone without triggering global open-file', async () => {
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'pdf2w-drop-overlay',
    })
    const { page } = launched
    try {
      await openPdf2wTab(page)
      await attachTempPdfInput(page, pdfPath)

      await page.evaluate(() => {
        const input = document.getElementById('e2e-pdf2w-file') as HTMLInputElement
        const dt = new DataTransfer()
        for (const f of Array.from(input.files ?? [])) dt.items.add(f)

        const home = document.querySelector('.home')!
        const dropzone = document.querySelector('.pdf2w-dropzone')!
        const title = document.querySelector('.pdf2w-dropzone-title')!

        window.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        home.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        dropzone.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        title.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        dropzone.dispatchEvent(
          new DragEvent('dragleave', {
            bubbles: true,
            cancelable: true,
            dataTransfer: dt,
            relatedTarget: title,
          }),
        )
        title.dispatchEvent(
          new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        title.dispatchEvent(
          new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
      })

      await expect(page.locator('.pdf2w-selected-file-name')).toContainText('sample-drop.pdf')
      await expect(page.locator('.home-drop-overlay')).toHaveCount(0)
      await expect(page.locator('.tab-bar .tab-item:not(.tab-home)')).toHaveCount(0)
    } finally {
      await closeAndSaveVideo(launched, 'pdf2w-drop-overlay-success')
    }
  })

  test('clears overlay on dragleave leaving window, Escape, dragend, and denied/missing file drop', async () => {
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'pdf2w-drop-overlay',
    })
    const { page } = launched
    try {
      await openPdf2wTab(page)
      await attachTempPdfInput(page, missingPdfPath)

      // 1. Drag over dropzone + child then dragleave outside window (relatedTarget = null)
      await page.evaluate(() => {
        const input = document.getElementById('e2e-pdf2w-file') as HTMLInputElement
        const dt = new DataTransfer()
        for (const f of Array.from(input.files ?? [])) dt.items.add(f)

        const home = document.querySelector('.home')!
        const dropzone = document.querySelector('.pdf2w-dropzone')!
        const title = document.querySelector('.pdf2w-dropzone-title')!

        window.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        home.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        dropzone.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        title.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        title.dispatchEvent(
          new DragEvent('dragleave', {
            bubbles: true,
            cancelable: true,
            dataTransfer: dt,
            relatedTarget: null,
          }),
        )
        window.dispatchEvent(
          new DragEvent('dragleave', {
            bubbles: true,
            cancelable: true,
            dataTransfer: dt,
            relatedTarget: null,
          }),
        )
      })
      await expect(page.locator('.home-drop-overlay')).toHaveCount(0)
      await expect(page.locator('.pdf2w-dropzone')).not.toHaveClass(/is-dragging/)

      // 2. Delete backing file so pdf2wAuthorizeDroppedPdf denies/returns null -> overlay & is-dragging must clear
      rmSync(missingPdfPath, { force: true })
      await page.evaluate(() => {
        const input = document.getElementById('e2e-pdf2w-file') as HTMLInputElement
        const dt = new DataTransfer()
        for (const f of Array.from(input.files ?? [])) dt.items.add(f)

        const dropzone = document.querySelector('.pdf2w-dropzone')!
        window.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        dropzone.dispatchEvent(
          new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
        dropzone.dispatchEvent(
          new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
      })
      await expect(page.locator('.home-drop-overlay')).toHaveCount(0)
      await expect(page.locator('.pdf2w-dropzone')).not.toHaveClass(/is-dragging/)

      // 3. Escape and dragend reset global overlay
      await page.evaluate(() => {
        const input = document.getElementById('e2e-pdf2w-file') as HTMLInputElement
        const dt = new DataTransfer()
        for (const f of Array.from(input.files ?? [])) dt.items.add(f)
        window.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
      })
      await expect(page.locator('.home-drop-overlay')).toHaveCount(1)
      await page.keyboard.press('Escape')
      await expect(page.locator('.home-drop-overlay')).toHaveCount(0)

      await page.evaluate(() => {
        const input = document.getElementById('e2e-pdf2w-file') as HTMLInputElement
        const dt = new DataTransfer()
        for (const f of Array.from(input.files ?? [])) dt.items.add(f)
        window.dispatchEvent(
          new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
      })
      await expect(page.locator('.home-drop-overlay')).toHaveCount(1)
      await page.evaluate(() => {
        window.dispatchEvent(new DragEvent('dragend', { bubbles: true, cancelable: true }))
      })
      await expect(page.locator('.home-drop-overlay')).toHaveCount(0)
    } finally {
      await closeAndSaveVideo(launched, 'pdf2w-drop-overlay-edge-cases')
    }
  })
})
