import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Design > Page Borders > None on a document with several sections: Word
 * writes a whole-document border into every section's w:sectPr. None clears
 * all of them, wherever the caret stands; clearing only the caret's section
 * left the border on screen (the canvas draws the first section's border)
 * and in the saved file.
 */

interface AidocsWindow {
  __aidocs?: { editor?: unknown }
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const BORDERS =
  '<w:pgBorders w:offsetFrom="page">' +
  ['top', 'left', 'bottom', 'right']
    .map((s) => `<w:${s} w:val="single" w:sz="12" w:space="24" w:color="auto"/>`)
    .join('') +
  '</w:pgBorders>'
const SECT =
  '<w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>' +
  BORDERS

async function twoSectionDocx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}"><w:body>` +
      '<w:p><w:r><w:t>First section</w:t></w:r></w:p>' +
      `<w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/>${SECT}</w:sectPr></w:pPr></w:p>` +
      '<w:p><w:r><w:t>Second section</w:t></w:r></w:p>' +
      `<w:sectPr>${SECT}</w:sectPr></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function showTab(page: Page, name: RegExp) {
  const tab = page.locator('.ribbon-tab', { hasText: name })
  if (!/\bactive\b/.test((await tab.getAttribute('class')) ?? '')) await tab.click()
}

test.describe('docs page border none', () => {
  let dir: string
  let docPath: string

  test.beforeEach(async () => {
    dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-pgborder-')))
    docPath = join(dir, 'borders.docx')
    writeFileSync(docPath, await twoSectionDocx())
  })

  test.afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  test('None removes the border of every section, caret in the last one', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-page-border-none',
      openFile: docPath,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      await page.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      await expect(page.locator('.page-border-overlay').first()).toBeVisible()
      await page.locator('.doc-page p', { hasText: 'Second section' }).first().click()
      await page.keyboard.press('End')

      await showTab(page, /^Design$/)
      await page.locator('button.rb-big', { hasText: 'Page Borders' }).click()
      await page.locator('[data-rb-panel] button', { hasText: /^None$/ }).click()
      await expect(page.locator('.page-border-overlay')).toHaveCount(0)

      await page.keyboard.press('Control+s')
      await expect
        .poll(
          async () => {
            const zip = await JSZip.loadAsync(readFileSync(docPath))
            const xml = (await zip.file('word/document.xml')?.async('string')) ?? ''
            return xml.includes('First section') ? (xml.match(/<w:pgBorders/g) ?? []).length : -1
          },
          { timeout: 20_000 },
        )
        .toBe(0)
    } finally {
      await closeAndSaveVideo(launched)
    }
  })
})
