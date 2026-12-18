import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * A formatting-only footer edit redraws the strips. Page gaps were reused unless
 * the footer's text or height changed, so giving the smallest run the size of the
 * others left the edited strip blank and the other pages on the old size; undo
 * did not bring it back either.
 */

const PAGES = 5
const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'

const MIXED_FOOTER =
  '<w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr="PAGE"/><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r><w:fldSimple w:instr="NUMPAGES"/>'

const CHAPTERS = Array.from(
  { length: PAGES },
  (_, i) =>
    `<w:p><w:r><w:t>Chapter ${i + 1}</w:t></w:r></w:p>` +
    (i + 1 < PAGES ? '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' : ''),
).join('')

async function docx(body: string, footer: string): Promise<Buffer> {
  const zip = new JSZip()
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const PKG = 'http://schemas.openxmlformats.org/package/2006'
  const XML = '<?xml version="1.0" encoding="UTF-8"?>'
  const type = (part: string) =>
    `application/vnd.openxmlformats-officedocument.wordprocessingml.${part}+xml`
  zip.file(
    '[Content_Types].xml',
    `${XML}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${type('document.main')}"/><Override PartName="/word/footer1.xml" ContentType="${type('footer')}"/><Override PartName="/word/styles.xml" ContentType="${type('styles')}"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  )
  zip.file(
    'word/_rels/document.xml.rels',
    `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/footer" Target="footer1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
  )
  zip.file(
    'word/styles.xml',
    `${XML}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="26"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
  )
  zip.file('word/footer1.xml', `${XML}<w:ftr xmlns:w="${W}"><w:p>${footer}</w:p></w:ftr>`)
  zip.file(
    'word/document.xml',
    `${XML}<w:document xmlns:w="${W}" xmlns:r="${REL}"><w:body>${body}<w:sectPr><w:footerReference w:type="default" r:id="rId1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

test('a footer size change shows on every page, and undo takes it back', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-footer-')))
  const file = join(dir, 'footer.docx')
  writeFileSync(file, await docx(CHAPTERS, MIXED_FOOTER))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-footer-format-redraw',
    openFile: file,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const strip = (n: number) => page.locator(`.page-gap-hf.page-hf-footer[data-hf-page="${n}"]`)
    await expect(strip(3)).toHaveText(`Page 3 / ${PAGES}`, { timeout: 30_000 })
    /** sizes (pt) of the runs drawn in page n's footer */
    const sizes = (n: number) =>
      strip(n)
        .locator('span')
        .evaluateAll((els) => [
          ...new Set(els.map((e) => Math.round(parseFloat(getComputedStyle(e).fontSize) * 0.75))),
        ])
    expect(await sizes(3)).toEqual([13, 10])

    await strip(2).dblclick()
    await expect(page.locator('.page-hf-editing')).toHaveCount(1)
    const box = page.locator('.mini-toolbar input.rb-font-size')
    await expect(page.locator('.page-hf-editor')).toBeFocused()
    await page.waitForTimeout(300)
    await page.keyboard.press(`${MOD}+a`)
    await box.click()
    await box.fill('13')
    await box.press('Enter')
    await page.keyboard.press('Escape')
    await page.keyboard.press('Escape')
    await expect(page.locator('.page-hf-editing')).toHaveCount(0)

    for (const n of [2, 3]) {
      await expect(strip(n)).toHaveText(`Page ${n} / ${PAGES}`)
      await expect.poll(() => sizes(n)).toEqual([13])
    }

    await page.locator('.doc-page').getByText('Chapter 2').click()
    await page.keyboard.press(`${MOD}+z`)
    for (const n of [2, 3]) {
      await expect(strip(n)).toHaveText(`Page ${n} / ${PAGES}`)
      await expect.poll(() => sizes(n)).toEqual([13, 10])
    }
  } finally {
    await closeAndSaveVideo(launched, 'docs-footer-format-redraw')
    rmSync(dir, { recursive: true, force: true })
  }
})

/**
 * A page turn inside a paragraph: its strips ignored the mouse, so that page's
 * footer could not be opened. Selecting all of a uniformly formatted footer also
 * left the floating toolbar hidden (formatting under the caret had not changed).
 */
test('a footer between two halves of a paragraph opens and takes a size', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-footer-')))
  const file = join(dir, 'footer.docx')
  const long = `<w:p><w:r><w:t>${'One long paragraph runs on. '.repeat(400)}</w:t></w:r></w:p>`
  writeFileSync(file, await docx(long, '<w:r><w:t>Plain footer</w:t></w:r>'))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-footer-format-redraw',
    openFile: file,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const strip = page.locator('.page-gap-inline .page-hf-footer[data-hf-page="1"]')
    await expect(strip).toHaveText('Plain footer', { timeout: 30_000 })

    await strip.dblclick({ timeout: 10_000 })
    await expect(page.locator('.page-hf-editor')).toBeFocused()
    await page.waitForTimeout(300)
    await page.keyboard.press(`${MOD}+a`)
    const box = page.locator('.mini-toolbar input.rb-font-size')
    await box.click({ timeout: 10_000 })
    await box.fill('20')
    await box.press('Enter')
    await page.keyboard.press('Escape')
    await page.keyboard.press('Escape')

    await expect(strip).toHaveText('Plain footer')
    await expect
      .poll(() =>
        strip
          .locator('span')
          .first()
          .evaluate((e) => Math.round(parseFloat(getComputedStyle(e).fontSize) * 0.75)),
      )
      .toBe(20)
  } finally {
    await closeAndSaveVideo(launched, 'docs-footer-format-redraw')
    rmSync(dir, { recursive: true, force: true })
  }
})

/**
 * A footer edit leaves its undo state on the document. A save that also moved
 * blocks took that for a changed document: it replaced the whole content, so the
 * view jumped and the undo history was gone.
 */
test('a footer edit, a chapter pulled up and a page break all undo after a save', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-footer-')))
  const file = join(dir, 'footer.docx')
  writeFileSync(file, await docx(CHAPTERS, MIXED_FOOTER))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-footer-format-redraw',
    openFile: file,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const strip = page.locator('.page-gap-hf.page-hf-footer[data-hf-page="2"]')
    await expect(strip).toHaveText(`Page 2 / ${PAGES}`, { timeout: 30_000 })
    const sizes = () =>
      strip
        .locator('span')
        .evaluateAll((els) => [
          ...new Set(els.map((e) => Math.round(parseFloat(getComputedStyle(e).fontSize) * 0.75))),
        ])

    await strip.dblclick()
    const box = page.locator('.mini-toolbar input.rb-font-size')
    await expect(page.locator('.page-hf-editor')).toBeFocused()
    await page.waitForTimeout(300)
    await page.keyboard.press(`${MOD}+a`)
    await box.click()
    await box.fill('13')
    await box.press('Enter')
    const saved = async () => {
      const before = statSync(file).mtimeMs
      await page.keyboard.press(`${MOD}+s`)
      await expect.poll(() => statSync(file).mtimeMs, { timeout: 15_000 }).not.toBe(before)
      await page.waitForTimeout(2000) // the editor takes the written file over
    }
    await saved() // with the strip still open: the save commits it
    await page.keyboard.press('Escape')
    await page.keyboard.press('Escape')
    await expect.poll(sizes).toEqual([13])

    const heading = page.locator('.doc-page').getByText('Chapter 4')
    const paragraphs = () => page.locator('.doc-page > p').count()
    const before = await paragraphs()
    await heading.click()
    await page.waitForTimeout(300) // the editor reads the new caret
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
    await page.waitForTimeout(300)
    await page.keyboard.press('Backspace')
    await expect.poll(paragraphs).toBe(before - 1)
    await page.waitForTimeout(700) // an undo step of its own
    await page.keyboard.press(`${MOD}+Enter`)
    await expect(strip).toHaveText(`Page 2 / ${PAGES}`)

    const top = () => heading.evaluate((e) => e.getBoundingClientRect().top)
    await page.waitForTimeout(1000)
    const at = await top()
    await saved()
    expect(Math.abs((await top()) - at)).toBeLessThan(60)

    await page.keyboard.press(`${MOD}+z`) // the page break
    await expect(strip).toHaveText(`Page 2 / ${PAGES - 1}`)
    await page.keyboard.press(`${MOD}+z`) // the chapter goes back down
    await expect.poll(paragraphs).toBe(before)
    expect(await sizes()).toEqual([13])
    await page.keyboard.press(`${MOD}+z`) // the footer
    await expect.poll(sizes).toEqual([13, 10])
  } finally {
    await closeAndSaveVideo(launched, 'docs-footer-format-redraw')
    rmSync(dir, { recursive: true, force: true })
  }
})
