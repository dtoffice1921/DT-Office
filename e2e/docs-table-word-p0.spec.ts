import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

interface AidocsWindow {
  __aidocs?: { editor?: { state?: unknown } }
}

function tableXml(rows: number, cols: number, prefix = ''): string {
  const grid = Array.from({ length: cols }, () => '<w:gridCol w:w="2400"/>').join('')
  const body = Array.from(
    { length: rows },
    (_, r) =>
      `<w:tr>${Array.from(
        { length: cols },
        (_, c) =>
          `<w:tc><w:p><w:r><w:t>${prefix}${String.fromCharCode(65 + c)}${r + 1}</w:t></w:r></w:p></w:tc>`,
      ).join('')}</w:tr>`,
  ).join('')
  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`
}

async function createGridDocx(): Promise<Buffer> {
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
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>${tableXml(3, 3)}<w:p><w:r><w:t>After</w:t></w:r></w:p>${tableXml(3, 3, 'T2-')}</w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'

async function selectedCellTexts(page: Page): Promise<string[]> {
  return page.evaluate(() =>
    Array.from(document.querySelectorAll('.doc-page .doc-table .selectedCell')).map((el) =>
      (el.textContent ?? '').replace(/\u200b/g, '').trim(),
    ),
  )
}

async function allCellTexts(page: Page, tableIndex = 0): Promise<string[]> {
  return page.evaluate((idx) => {
    const tbl = document.querySelectorAll('.doc-page .doc-table')[idx]
    if (!tbl) return []
    return Array.from(
      tbl.querySelectorAll('tr:not(.page-gap-table) > td, tr:not(.page-gap-table) > th'),
    ).map((el) => (el.textContent ?? '').replace(/\u200b/g, '').trim())
  }, tableIndex)
}

async function cellBox(page: Page, row: number, col: number, tableIndex = 0) {
  const loc = page
    .locator('.doc-page .doc-table')
    .nth(tableIndex)
    .locator('tr:not(.page-gap-table)')
    .nth(row)
    .locator('td, th')
    .nth(col)
  await loc.scrollIntoViewIfNeeded()
  const box = await loc.boundingBox()
  if (!box) throw new Error(`Missing box for cell (${row},${col}) in table ${tableIndex}`)
  return box
}

async function tableBox(page: Page) {
  const box = await page.locator('.doc-page .doc-table').first().boundingBox()
  if (!box) throw new Error('Missing table box')
  return box
}

test.describe('Docs Word-like Table Selection (P0)', () => {
  let dir: string
  let docPath: string

  test.beforeEach(async () => {
    dir = realpathSync(mkdtempSync(join(tmpdir(), 'dtoffice-e2e-table-p0-')))
    docPath = join(dir, 'grid3x3.docx')
    writeFileSync(docPath, await createGridDocx())
  })

  test.afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  test('P0a-P0f: cell/row/column/table selection, Delete/Backspace clear, and clipboard copy/cut/paste', async () => {
    test.setTimeout(180_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-table-word-p0',
      openFile: docPath,
    })
    const { app } = launched
    try {
      const editorPage = await waitForPageWithUrl(app, '://docs/')
      await editorPage.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      await expect(editorPage.locator('.doc-page .doc-table').first()).toBeVisible()

      // --- P0a.1: click cell puts collapsed caret inside (0 selected cells)
      const c00 = await cellBox(editorPage, 0, 0)
      const c11 = await cellBox(editorPage, 1, 1)
      const c12 = await cellBox(editorPage, 1, 2)
      await editorPage.mouse.click(c00.x + c00.width / 2, c00.y + c00.height / 2)
      expect(await selectedCellTexts(editorPage)).toEqual([])

      // --- P0a.2: drag across (0,0) -> (1,1) produces rectangular CellSelection (4 cells)
      await editorPage.mouse.move(c00.x + c00.width / 2, c00.y + c00.height / 2)
      await editorPage.mouse.down()
      await editorPage.mouse.move(c11.x + c11.width / 2, c11.y + c11.height / 2, { steps: 10 })
      await editorPage.mouse.up()
      expect(await selectedCellTexts(editorPage)).toEqual(['A1', 'B1', 'A2', 'B2'])

      // --- P0a.3: single-cell selection via inner-left edge & triple-click
      await editorPage.mouse.move(c00.x + 4, c00.y + c00.height / 2)
      await expect(editorPage.locator('.doc-page')).toHaveAttribute(
        'data-table-select-zone',
        'cell',
      )
      await editorPage.mouse.click(c00.x + 4, c00.y + c00.height / 2)
      expect(await selectedCellTexts(editorPage)).toEqual(['A1'])

      const c01 = await cellBox(editorPage, 0, 1)
      await editorPage.mouse.click(c01.x + c01.width / 2, c01.y + c01.height / 2, {
        clickCount: 3,
      })
      expect(await selectedCellTexts(editorPage)).toEqual(['B1'])

      // --- P0a.4: Shift+Click extends rectangular selection
      await editorPage.mouse.click(c00.x + c00.width / 2, c00.y + c00.height / 2)
      await editorPage.keyboard.down('Shift')
      await editorPage.mouse.click(c12.x + c12.width / 2, c12.y + c12.height / 2)
      await editorPage.keyboard.up('Shift')
      expect(await selectedCellTexts(editorPage)).toEqual(['A1', 'B1', 'C1', 'A2', 'B2', 'C2'])

      // --- P0a.5: Shift+ArrowRight / Shift+ArrowDown extends CellSelection and clamps at edge
      await editorPage.mouse.click(c00.x + c00.width - 10, c00.y + c00.height / 2)
      await editorPage.keyboard.press('Shift+ArrowRight')
      await expect.poll(() => selectedCellTexts(editorPage)).toEqual(['A1', 'B1'])
      await editorPage.keyboard.press('Shift+ArrowDown')
      await expect.poll(() => selectedCellTexts(editorPage)).toEqual(['A1', 'B1', 'A2', 'B2'])
      await editorPage.keyboard.press('Shift+ArrowRight')
      await expect
        .poll(() => selectedCellTexts(editorPage))
        .toEqual(['A1', 'B1', 'C1', 'A2', 'B2', 'C2'])
      // Past rightmost column keeps CellSelection intact
      await editorPage.keyboard.press('Shift+ArrowRight')
      await expect
        .poll(() => selectedCellTexts(editorPage))
        .toEqual(['A1', 'B1', 'C1', 'A2', 'B2', 'C2'])

      // --- P0b: left margin hover + click 1 row + drag 2 rows
      const tbl = await tableBox(editorPage)
      const c10 = await cellBox(editorPage, 1, 0)
      await editorPage.mouse.move(tbl.x - 10, c10.y + c10.height / 2)
      await expect(editorPage.locator('.doc-page')).toHaveAttribute('data-table-select-zone', 'row')
      await editorPage.mouse.click(tbl.x - 10, c10.y + c10.height / 2)
      expect(await selectedCellTexts(editorPage)).toEqual(['A2', 'B2', 'C2'])

      await editorPage.mouse.move(tbl.x - 10, c00.y + c00.height / 2)
      await editorPage.mouse.down()
      await editorPage.mouse.move(tbl.x - 10, c10.y + c10.height / 2, { steps: 6 })
      await editorPage.mouse.up()
      expect(await selectedCellTexts(editorPage)).toEqual(['A1', 'B1', 'C1', 'A2', 'B2', 'C2'])

      // --- P0c: top edge hover + click 1 col + drag 2 cols
      await editorPage.mouse.move(c01.x + c01.width / 2, tbl.y - 5)
      await expect(editorPage.locator('.doc-page')).toHaveAttribute('data-table-select-zone', 'col')
      await editorPage.mouse.click(c01.x + c01.width / 2, tbl.y - 5)
      expect(await selectedCellTexts(editorPage)).toEqual(['B1', 'B2', 'B3'])

      await editorPage.mouse.move(c00.x + c00.width / 2, tbl.y - 5)
      await editorPage.mouse.down()
      await editorPage.mouse.move(c01.x + c01.width / 2, tbl.y - 5, { steps: 6 })
      await editorPage.mouse.up()
      expect(await selectedCellTexts(editorPage)).toEqual(['A1', 'B1', 'A2', 'B2', 'A3', 'B3'])

      // --- P0d: table handle click selects entire table
      await editorPage.mouse.move(c11.x + c11.width / 2, c11.y + c11.height / 2)
      const handle = editorPage.locator('.doc-table-handle')
      await expect(handle).toBeVisible()
      await handle.click()
      await expect(editorPage.locator('.doc-page .doc-table.ProseMirror-selectednode')).toHaveCount(
        1,
      )

      // --- P0e: click outside deselects; Delete and Backspace clear contents without deleting table
      await editorPage.getByText('After', { exact: true }).click()
      await expect(editorPage.locator('.doc-page .doc-table.ProseMirror-selectednode')).toHaveCount(
        0,
      )
      expect(await selectedCellTexts(editorPage)).toEqual([])

      // Select row 0 and press Delete
      await editorPage.mouse.click(tbl.x - 10, c00.y + c00.height / 2)
      await editorPage.keyboard.press('Delete')
      expect(await allCellTexts(editorPage)).toEqual([
        '',
        '',
        '',
        'A2',
        'B2',
        'C2',
        'A3',
        'B3',
        'C3',
      ])
      await editorPage.keyboard.press(`${MOD}+z`)
      expect(await allCellTexts(editorPage)).toEqual([
        'A1',
        'B1',
        'C1',
        'A2',
        'B2',
        'C2',
        'A3',
        'B3',
        'C3',
      ])

      // Select row 1 and press Backspace
      await editorPage.mouse.click(tbl.x - 10, c10.y + c10.height / 2)
      await editorPage.keyboard.press('Backspace')
      expect(await allCellTexts(editorPage)).toEqual([
        'A1',
        'B1',
        'C1',
        '',
        '',
        '',
        'A3',
        'B3',
        'C3',
      ])
      await editorPage.keyboard.press(`${MOD}+z`)

      // Select whole table via handle and press Backspace -> clears contents, table structure intact
      await editorPage.mouse.move(c11.x + c11.width / 2, c11.y + c11.height / 2)
      await expect(handle).toBeVisible()
      await handle.click()
      await editorPage.keyboard.press('Backspace')
      await expect(editorPage.locator('.doc-page .doc-table')).toHaveCount(2)
      expect(await allCellTexts(editorPage)).toEqual(['', '', '', '', '', '', '', '', ''])
      await editorPage.keyboard.press(`${MOD}+z`)
      expect(await allCellTexts(editorPage)).toEqual([
        'A1',
        'B1',
        'C1',
        'A2',
        'B2',
        'C2',
        'A3',
        'B3',
        'C3',
      ])

      // --- P0f: Copy 2x2 rectangular range -> clipboard has <table> HTML & TSV -> Paste -> Cut row
      await editorPage.mouse.move(c00.x + c00.width / 2, c00.y + c00.height / 2)
      await editorPage.mouse.down()
      await editorPage.mouse.move(c11.x + c11.width / 2, c11.y + c11.height / 2, { steps: 10 })
      await editorPage.mouse.up()
      expect(await selectedCellTexts(editorPage)).toEqual(['A1', 'B1', 'A2', 'B2'])
      await editorPage.keyboard.press(`${MOD}+c`)

      const clipAfterCopy = await app.evaluate(({ clipboard }) => ({
        html: clipboard.readHTML(),
        text: clipboard.readText(),
      }))
      expect(clipAfterCopy.html.toLowerCase()).toContain('<table')
      expect(clipAfterCopy.html).toContain('A1')
      expect(clipAfterCopy.html).toContain('B2')
      expect(clipAfterCopy.text).toContain('A1\tB1')

      // Paste at (1,1) in Table 1 -> updates (1,1)..(2,2) cleanly
      await editorPage.mouse.click(c11.x + c11.width / 2, c11.y + c11.height / 2)
      await editorPage.keyboard.press(`${MOD}+v`)
      expect(await allCellTexts(editorPage)).toEqual([
        'A1',
        'B1',
        'C1',
        'A2',
        'A1',
        'B1',
        'A3',
        'A2',
        'B2',
      ])
      await editorPage.keyboard.press(`${MOD}+z`)

      // Cross-table paste into Table 2 at (0,0) -> updates Table 2 cleanly
      const t2c00 = await cellBox(editorPage, 0, 0, 1)
      await editorPage.mouse.click(t2c00.x + t2c00.width / 2, t2c00.y + t2c00.height / 2)
      await expect
        .poll(() =>
          editorPage.evaluate(() => {
            const ed = (
              window as unknown as {
                __aidocs?: {
                  editor?: {
                    state: { selection: { $from: { parent: { textContent: string } } } }
                  }
                }
              }
            ).__aidocs?.editor
            return ed?.state.selection.$from.parent.textContent ?? null
          }),
        )
        .toBe('T2-A1')
      await editorPage.keyboard.press(`${MOD}+v`)
      await expect
        .poll(() => allCellTexts(editorPage, 1))
        .toEqual(['A1', 'B1', 'T2-C1', 'A2', 'B2', 'T2-C2', 'T2-A3', 'T2-B3', 'T2-C3'])
      await editorPage.keyboard.press(`${MOD}+z`)

      // Cut row 0 -> copies to clipboard AND clears row 0 without removing row
      const tbl1After = await tableBox(editorPage)
      const c00After = await cellBox(editorPage, 0, 0, 0)
      await editorPage.mouse.click(tbl1After.x - 10, c00After.y + c00After.height / 2)
      await editorPage.keyboard.press(`${MOD}+x`)
      const clipAfterCut = await app.evaluate(({ clipboard }) => ({
        html: clipboard.readHTML(),
        text: clipboard.readText(),
      }))
      expect(clipAfterCut.html.toLowerCase()).toContain('<table')
      expect(clipAfterCut.html).toContain('C1')
      expect(await allCellTexts(editorPage)).toEqual([
        '',
        '',
        '',
        'A2',
        'B2',
        'C2',
        'A3',
        'B3',
        'C3',
      ])
    } finally {
      await closeAndSaveVideo(launched, 'docs-table-word-p0')
    }
  })
})
