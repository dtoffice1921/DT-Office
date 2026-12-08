/**
 * Word-style continuous text selection across table cells
 * (genspark-ai/genoffice#2329): dragging from one cell into another extends
 * the text selection across the boundary instead of jumping to a
 * cell-selection rectangle, and deleting or typing over it clears the covered
 * text while every cell it crossed survives.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const WORDS = ['Alpha', 'Bravo', 'Charlie', 'Delta']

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
  const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
  const cell = (t: string) => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`
  const rows = [WORDS.slice(0, 2), WORDS.slice(2)]
    .map((r) => `<w:tr>${r.map(cell).join('')}</w:tr>`)
    .join('')
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${p('before')}<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>${p('after')}</w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** the four cell texts in reading order */
const cellTexts = (page: import('@playwright/test').Page): Promise<string[]> =>
  page.evaluate(() =>
    Array.from(
      document.querySelectorAll('.doc-page table.doc-table td, .doc-page table.doc-table th'),
    ).map((c) => (c.textContent ?? '').replace(/\u200b/g, '').trim()),
  )

interface DragProbe {
  selected: string
  pmSelected: string
  startCell: number
  endCell: number
}

/** the first word occurrence's horizontal extent, at its text-line height */
async function wordEdges(
  page: import('@playwright/test').Page,
  word: string,
): Promise<{ startX: number; endX: number; y: number }> {
  return page.evaluate((w) => {
    const walker = document.createTreeWalker(
      document.querySelector('.doc-page')!,
      NodeFilter.SHOW_TEXT,
    )
    let tn: Node | null
    while ((tn = walker.nextNode())) {
      const i = (tn.textContent ?? '').indexOf(w)
      if (i < 0) continue
      const r = document.createRange()
      r.setStart(tn, i)
      r.setEnd(tn, i + w.length)
      const b = r.getBoundingClientRect()
      return { startX: b.left, endX: b.right, y: b.top + b.height / 2 }
    }
    throw new Error(`word not found: ${w}`)
  }, word)
}

async function dragOutToAfterParagraph(page: import('@playwright/test').Page): Promise<void> {
  const table = page.locator('.doc-page table.doc-table').first()
  await table.waitFor()
  await page.waitForTimeout(800)
  // Drag from "Charlie" (bottom-left cell) directly down into the "after" body paragraph:
  // exits the table into body text so CrossCellDrag keeps a continuous linear TextSelection
  // while leaving same-table drags to rectangular Word CellSelection.
  const first = await wordEdges(page, WORDS[2])
  const after = await wordEdges(page, 'after')
  const sx = first.startX + 2
  const sy = first.y
  const ex = after.endX - 2
  const ey = after.y
  await page.mouse.move(sx, sy)
  await page.mouse.down()
  for (let step = 1; step <= 12; step++) {
    await page.mouse.move(sx + ((ex - sx) * step) / 12, sy + ((ey - sy) * step) / 12)
    await page.waitForTimeout(30)
  }
  await page.mouse.up()
  await page.waitForTimeout(300)
}

async function dragProbe(page: import('@playwright/test').Page): Promise<DragProbe> {
  return page.evaluate(() => {
    const sel = window.getSelection()
    const cells = Array.from(
      document.querySelectorAll('.doc-page table.doc-table td, .doc-page table.doc-table th'),
    )
    const cellIndex = (node: Node | null): number => {
      for (let el = node; el; el = el.parentNode) {
        const at = cells.indexOf(el as Element)
        if (at !== -1) return at
      }
      return -1
    }
    const ed = (
      window as unknown as {
        __aidocs?: {
          editor?: {
            state: {
              selection: { from: number; to: number }
              doc: {
                textBetween: (from: number, to: number, blockSep?: string) => string
              }
            }
            view: { domAtPos: (pos: number) => { node: Node } }
          }
        }
      }
    ).__aidocs?.editor
    const pmFrom = ed?.state.selection.from ?? 0
    const pmTo = ed?.state.selection.to ?? 0
    const pmSelected = ed ? ed.state.doc.textBetween(pmFrom, pmTo, ' ') : ''
    const startDom = ed ? ed.view.domAtPos(pmFrom).node : null
    const endDom = ed ? ed.view.domAtPos(pmTo).node : null
    return {
      selected: sel?.toString() ?? '',
      pmSelected,
      startCell: cellIndex(startDom ?? (sel?.rangeCount ? sel.getRangeAt(0).startContainer : null)),
      endCell: cellIndex(endDom ?? (sel?.rangeCount ? sel.getRangeAt(0).endContainer : null)),
    }
  })
}

test('a drag from a cell out into body text selects continuously across the table boundary', async () => {
  test.setTimeout(150_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-cross-cell-drag-')))
  const docPath = join(dir, 'table.docx')
  writeFileSync(docPath, await docx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-table-cross-cell-drag',
    openFile: docPath,
  })
  const { app } = launched
  try {
    const page = await waitForPageWithUrl(app, '://docs/')
    await dragOutToAfterParagraph(page)
    const probe = await dragProbe(page)
    expect(probe.pmSelected.length).toBeGreaterThan(WORDS[2].length)
    expect(probe.startCell).toBe(2)
    expect(probe.endCell).toBe(-1)
    expect(probe.pmSelected).toContain('Charlie')
    expect(probe.pmSelected).toContain('after')

    await page.keyboard.press('Backspace')
    await page.waitForTimeout(300)
    const texts = await cellTexts(page)
    // Word's delete: the covered text goes, every cell survives
    expect(texts).toHaveLength(4)
    expect(texts[2]).not.toBe(WORDS[2])
    expect(texts[3]).toBe('')
  } finally {
    await closeAndSaveVideo(launched)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('typing over a table-to-body cross-boundary selection replaces it in the start cell', async () => {
  test.setTimeout(150_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-cross-cell-type-')))
  const docPath = join(dir, 'table.docx')
  writeFileSync(docPath, await docx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-table-cross-cell-type',
    openFile: docPath,
  })
  const { app } = launched
  try {
    const page = await waitForPageWithUrl(app, '://docs/')
    await dragOutToAfterParagraph(page)
    await page.keyboard.type('X')
    await page.waitForTimeout(300)
    const texts = await cellTexts(page)
    expect(texts).toHaveLength(4)
    expect(texts[2]).toContain('X')
    expect(texts[3]).toBe('')
  } finally {
    await closeAndSaveVideo(launched)
    rmSync(dir, { recursive: true, force: true })
  }
})
