import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * An edit deep in a long document keeps the reader's place. The pagination pass
 * after it hides every page gap while measuring; at exactly 100% zoom the scroll
 * offset was not put back, so the view landed pages below the edit. An edit that
 * moves the caret's line to another page takes the view along.
 */

const PAGES = 30

async function docx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  const NS =
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/header" Target="header1.xml"/><Relationship Id="rId2" Type="${REL}/footer" Target="footer1.xml"/></Relationships>`,
  )
  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${NS}><w:p><w:r><w:t>Running title</w:t></w:r></w:p></w:hdr>`,
  )
  zip.file(
    'word/footer1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:ftr ${NS}><w:p><w:r><w:t>Running foot</w:t></w:r></w:p></w:ftr>`,
  )
  const sect = (w: number, h: number) =>
    `<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const cell = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
  const table = (n: number) =>
    `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(`Seal ${n}`)}${cell(`Signed ${n}`)}</w:tr></w:tbl>`
  // every page ends early at a break-only paragraph and holds a signature table,
  // and a landscape section follows, like a report with appendices
  const body = Array.from({ length: PAGES }, (_, i) => {
    const lines = Array.from(
      { length: 12 },
      (_, n) =>
        `<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr><w:r><w:t>Chapter ${i + 1} line ${n + 1} end</w:t></w:r></w:p>` +
        (n === 0 ? table(i + 1) : ''),
    )
    return lines.join('') + (i + 1 < PAGES ? '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' : '')
  }).join('')
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${body}<w:p><w:pPr>${sect(11906, 16838)}</w:pPr></w:p><w:p><w:r><w:t>Appendix</w:t></w:r></w:p>${sect(16838, 11906)}</w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface EditorWindow {
  __aidocs: {
    editor: {
      state: {
        selection: { from: number }
        doc: {
          descendants: (
            f: (n: { isTextblock: boolean; textContent: string }, p: number) => void,
          ) => void
        }
      }
      view: { coordsAtPos: (pos: number) => { top: number } }
      once: (event: 'update', handler: () => void) => void
      commands: { focus: () => void; setTextSelection: (pos: number) => void }
    }
  }
}

/** caret at the start of the paragraph `text`, 300px below the viewport's top */
const placeCaret = (page: Page, text: string) =>
  page.evaluate((text) => {
    const { editor } = (window as unknown as EditorWindow).__aidocs
    let pos = -1
    editor.state.doc.descendants((n, p) => {
      if (n.isTextblock && n.textContent === text) pos = p + 1
    })
    editor.commands.focus()
    editor.commands.setTextSelection(pos)
    const scroller = document.querySelector<HTMLElement>('.editor-scroll')!
    scroller.scrollTop +=
      editor.view.coordsAtPos(pos).top - scroller.getBoundingClientRect().top - 300
  }, text)

const place = (page: Page) =>
  page.evaluate(() => {
    const { editor } = (window as unknown as EditorWindow).__aidocs
    const scroller = document.querySelector<HTMLElement>('.editor-scroll')!
    return {
      scroll: scroller.scrollTop,
      caret:
        editor.view.coordsAtPos(editor.state.selection.from).top -
        scroller.getBoundingClientRect().top,
    }
  })

test('an edit at 100% zoom keeps the caret where it was on screen', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-scroll-')))
  const file = join(dir, 'long.docx')
  writeFileSync(file, await docx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-edit-keeps-scroll',
    openFile: file,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const gaps = page.locator('.doc-page .page-gap')
    await expect(gaps).toHaveCount(PAGES, { timeout: 30_000 })
    await page.locator('.zoom-slider').fill('100')
    await expect(page.locator('.zoom-value')).toHaveText('100%')
    await page.waitForTimeout(1500)

    // a table cell right below a page turn, with that turn at the viewport's top
    await placeCaret(page, 'Signed 8')
    await page.waitForTimeout(800)
    const typed = await place(page)
    await page.keyboard.type('17 ')
    await page.waitForTimeout(1500)
    const afterTyping = await place(page)
    expect(Math.abs(afterTyping.scroll - typed.scroll)).toBeLessThan(2)
    expect(Math.abs(afterTyping.caret - typed.caret)).toBeLessThan(2)

    // the chapter moves up to the page before: the view goes with it
    await placeCaret(page, 'Chapter 20 line 1 end')
    await page.waitForTimeout(800)
    const removed = await place(page)
    // page gaps in the first frame painted after the edit: a later pass left the
    // next page's header shifted over the old page sheets for a moment
    const firstFrame = page.evaluate(
      () =>
        new Promise<number>((resolve) => {
          const { editor } = (window as unknown as EditorWindow).__aidocs
          editor.once('update', () =>
            requestAnimationFrame(() =>
              setTimeout(() => resolve(document.querySelectorAll('.doc-page .page-gap').length)),
            ),
          )
        }),
    )
    await page.waitForTimeout(100)
    await page.keyboard.press('Backspace')
    expect(await firstFrame).toBe(PAGES - 1)
    await expect(gaps).toHaveCount(PAGES - 1)
    await page.waitForTimeout(1000)
    const afterRemoval = await place(page)
    expect(afterRemoval.scroll).toBeLessThan(removed.scroll - 100)
    expect(Math.abs(afterRemoval.caret - removed.caret)).toBeLessThan(60)
  } finally {
    await closeAndSaveVideo(launched, 'docs-edit-keeps-scroll')
    rmSync(dir, { recursive: true, force: true })
  }
})
