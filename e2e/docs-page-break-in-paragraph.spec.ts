import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * A page break at the start of a paragraph's text (w:br page + text in one w:p)
 * turns the page inside the paragraph. The page it leaves is as tall as any
 * other, and the crop marks stay on the page's own text corners even when a
 * landscape section makes the shared paper wider than a portrait page.
 * Backspace after a break-only paragraph removes the break.
 */

interface EditorWindow {
  __aidocs?: {
    editor?: {
      state: { selection: { $from: { parentOffset: number; parent: { textContent: string } } } }
    }
  }
}

const PORTRAIT = { w: 11906, h: 16838 }
const px = (twips: number) => (twips / 1440) * 96

const p = (text: string, pre = '') =>
  `<w:p><w:r>${pre}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const sect = (w: number, h: number) =>
  `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
const BR = '<w:br w:type="page"/>'

async function docx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  const body = [
    p('Page one'),
    p('Joined heading', BR),
    `<w:p><w:r>${BR}</w:r></w:p>`,
    p('Separate heading'),
    `<w:p><w:pPr>${sect(PORTRAIT.w, PORTRAIT.h)}</w:pPr></w:p>`,
    p('Landscape'),
    sect(PORTRAIT.h, PORTRAIT.w),
  ].join('')
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

test('a page break inside a paragraph leaves a full page; Backspace removes a lone break', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-br-para-')))
  const file = join(dir, 'break.docx')
  writeFileSync(file, await docx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-page-break-in-paragraph',
    openFile: file,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const gaps = page.locator('.doc-page .page-gap')
    await expect(gaps).toHaveCount(3, { timeout: 30_000 })

    // unzoomed px: first page's paper top to the first gap's gray band, and where
    // each crop-mark corner falls on the shared paper
    const geo = await page.evaluate(() => {
      const pm = document.querySelector<HTMLElement>('.doc-page')!
      const paper = pm.getBoundingClientRect()
      const zoom = parseFloat(pm.closest<HTMLElement>('.doc-zoom')?.style.zoom || '1') || 1
      const gap = document.querySelector<HTMLElement>('.doc-page .page-gap')!
      const r = gap.getBoundingClientRect()
      const v = (name: string) => parseFloat(gap.style.getPropertyValue(name))
      return {
        inline: gap.classList.contains('page-gap-inline'),
        pageHeight: (r.top - paper.top) / zoom + v('--gap-mb'),
        left: (r.left - paper.left) / zoom + v('--gap-cm-pl'),
        right: (paper.right - r.right) / zoom + v('--gap-cm-pr'),
      }
    })
    const pageLeft = (px(PORTRAIT.h) - px(PORTRAIT.w)) / 2
    expect(geo.inline).toBe(true)
    expect(Math.abs(geo.pageHeight - px(PORTRAIT.h))).toBeLessThan(3)
    expect(Math.abs(geo.left - (pageLeft + px(1701)))).toBeLessThan(2)
    expect(Math.abs(geo.right - (pageLeft + px(1134)))).toBeLessThan(2)

    await page.locator('.doc-page p', { hasText: 'Separate heading' }).click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
    // the editor takes the native caret over on selectionchange, after the key
    await expect
      .poll(() =>
        page.evaluate(() => {
          const { $from } = (window as unknown as EditorWindow).__aidocs!.editor!.state.selection
          return `${$from.parentOffset}:${$from.parent.textContent}`
        }),
      )
      .toBe('0:Separate heading')
    await page.keyboard.press('Backspace')
    await expect(gaps).toHaveCount(2)
    await expect(page.locator('.doc-page br.doc-page-br')).toHaveCount(1)
    await expect(page.locator('.doc-page p', { hasText: /^Separate heading$/ })).toHaveCount(1)
  } finally {
    await closeAndSaveVideo(launched, 'docs-page-break-in-paragraph')
    rmSync(dir, { recursive: true, force: true })
  }
})
