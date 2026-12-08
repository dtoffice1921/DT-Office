import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

interface AidocsWindow {
  __aidocs?: {
    editor?: {
      state: {
        selection: {
          from: number
          to: number
          $from: { parent: { textContent: string } }
        }
      }
    }
    save?: () => Promise<unknown>
  }
}

function tableXml(rows: number, cols: number): string {
  const grid = Array.from({ length: cols }, () => '<w:gridCol w:w="2400"/>').join('')
  const body = Array.from(
    { length: rows },
    (_, r) =>
      `<w:tr>${Array.from(
        { length: cols },
        (_, c) =>
          `<w:tc><w:p><w:r><w:t>${String.fromCharCode(65 + c)}${r + 1}</w:t></w:r></w:p></w:tc>`,
      ).join('')}</w:tr>`,
  ).join('')
  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`
}

async function createGridDocx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>${tableXml(3, 3)}<w:p><w:r><w:t>After</w:t></w:r></w:p></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function documentXml(path: string): Promise<string> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  return zip.file('word/document.xml')!.async('string')
}

const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'

async function rowTexts(page: Page, row: number): Promise<string[]> {
  return page.evaluate((r) => {
    const tr = document.querySelectorAll('.doc-page .doc-table tr:not(.page-gap-table)')[r]
    if (!tr) return []
    return Array.from(tr.querySelectorAll('td, th')).map((el) =>
      (el.textContent ?? '').replace(/\u200b/g, '').trim(),
    )
  }, row)
}

async function rowCount(page: Page): Promise<number> {
  return page.locator('.doc-page .doc-table').first().locator('tr:not(.page-gap-table)').count()
}

async function activeParaText(page: Page): Promise<string> {
  return page.evaluate(() => {
    const ed = (window as unknown as AidocsWindow).__aidocs?.editor
    return ed?.state.selection.$from.parent.textContent ?? ''
  })
}

async function cellBox(page: Page, row: number, col: number) {
  const loc = page
    .locator('.doc-page .doc-table')
    .first()
    .locator('tr:not(.page-gap-table)')
    .nth(row)
    .locator('td, th')
    .nth(col)
  const box = await loc.boundingBox()
  if (!box) throw new Error(`Missing box for cell (${row},${col})`)
  return box
}

async function tableBox(page: Page) {
  const box = await page.locator('.doc-page .doc-table').first().boundingBox()
  if (!box) throw new Error('Missing table box')
  return box
}

async function clickContextSubmenu(page: Page, parentText: string, childText: string) {
  const parent = page.locator('.ctx-menu .ctx-item', { hasText: parentText }).first()
  await parent.hover()
  const box = await parent.boundingBox()
  if (box) {
    // Move horizontally into the submenu so we never graze sibling items and close it
    await page.mouse.move(box.x + box.width - 2, box.y + box.height / 2)
  }
  const child = page.locator('.ctx-submenu .ctx-item', { hasText: childText }).first()
  await expect(child).toBeVisible()
  await child.click()
}

test.describe('Docs Word-like Table Structure (P1)', () => {
  let dir: string
  let docPath: string

  test.beforeEach(async () => {
    dir = realpathSync(mkdtempSync(join(tmpdir(), 'dtoffice-e2e-table-p1-')))
    docPath = join(dir, 'grid3x3-p1.docx')
    writeFileSync(docPath, await createGridDocx())
  })

  test.afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  test('P1a-P1c: Tab nav/append, context menu + hover + buttons, transitive merge & split, independent undo/redo', async () => {
    test.setTimeout(180_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-table-word-p1',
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
      const table = editorPage.locator('.doc-page .doc-table').first()
      await expect(table).toBeVisible()
      const cell = (r: number, c: number) =>
        table.locator('tr:not(.page-gap-table)').nth(r).locator('td, th').nth(c)

      // --- P1a: Tab / Shift+Tab navigation and Tab-at-last-cell append
      await cell(0, 0).click()
      await expect.poll(() => activeParaText(editorPage)).toBe('A1')
      await editorPage.keyboard.press('Tab')
      await expect.poll(() => activeParaText(editorPage)).toBe('B1')
      await editorPage.keyboard.press('Tab')
      await expect.poll(() => activeParaText(editorPage)).toBe('C1')
      await editorPage.keyboard.press('Shift+Tab')
      await expect.poll(() => activeParaText(editorPage)).toBe('B1')

      await cell(2, 2).click()
      await expect.poll(() => activeParaText(editorPage)).toBe('C3')
      await editorPage.keyboard.press('Tab')
      expect(await rowCount(editorPage)).toBe(4)
      await editorPage.keyboard.type('NewRow')
      expect(await rowTexts(editorPage, 3)).toEqual(['NewRow', '', ''])
      // Undo typing, then undo Tab row append (closeHistory separates them)
      await editorPage.keyboard.press(`${MOD}+z`)
      await editorPage.keyboard.press(`${MOD}+z`)
      await expect.poll(() => rowCount(editorPage)).toBe(3)

      // --- P1b.1: Context menu insert / delete row, column, and table
      await cell(1, 1).click({ button: 'right' })
      await clickContextSubmenu(editorPage, 'Insert', 'Insert Above')
      expect(await rowCount(editorPage)).toBe(4)
      expect(await rowTexts(editorPage, 1)).toEqual(['', '', ''])
      await editorPage.keyboard.press(`${MOD}+z`)
      expect(await rowCount(editorPage)).toBe(3)

      await cell(1, 1).click({ button: 'right' })
      await clickContextSubmenu(editorPage, 'Insert', 'Insert Right')
      expect(await rowTexts(editorPage, 0)).toEqual(['A1', 'B1', '', 'C1'])
      await editorPage.keyboard.press(`${MOD}+z`)
      expect(await rowTexts(editorPage, 0)).toEqual(['A1', 'B1', 'C1'])

      await cell(1, 1).click({ button: 'right' })
      await clickContextSubmenu(editorPage, 'Delete', 'Delete Table')
      await expect(editorPage.locator('.doc-page .doc-table')).toHaveCount(0)
      await editorPage.keyboard.press(`${MOD}+z`)
      await expect(editorPage.locator('.doc-page .doc-table')).toHaveCount(1)

      // --- P1b.2: Word-style + hover buttons on row and column borders
      const tbl = await tableBox(editorPage)
      const c00 = await cellBox(editorPage, 0, 0)
      await editorPage.mouse.move(tbl.x - 6, c00.y + c00.height)
      const addRowBtn = editorPage.locator('.doc-table-add-row-btn')
      await expect(addRowBtn).toBeVisible()
      await addRowBtn.click()
      expect(await rowCount(editorPage)).toBe(4)
      expect(await rowTexts(editorPage, 0)).toEqual(['A1', 'B1', 'C1'])
      expect(await rowTexts(editorPage, 1)).toEqual(['', '', ''])
      expect(await rowTexts(editorPage, 2)).toEqual(['A2', 'B2', 'C2'])
      await editorPage.keyboard.press(`${MOD}+z`)
      expect(await rowCount(editorPage)).toBe(3)

      await editorPage.locator('.doc-page p', { hasText: 'Before' }).first().click()
      const tblCol = await tableBox(editorPage)
      const c00Col = await cellBox(editorPage, 0, 0)
      await editorPage.mouse.move(c00Col.x + c00Col.width, tblCol.y - 2)
      const addColBtn = editorPage.locator('.doc-table-add-col-btn')
      await expect(addColBtn).toBeVisible()
      await addColBtn.click()
      expect(await rowTexts(editorPage, 0)).toEqual(['A1', '', 'B1', 'C1'])
      await editorPage.keyboard.press(`${MOD}+z`)
      expect(await rowTexts(editorPage, 0)).toEqual(['A1', 'B1', 'C1'])

      // --- P1c.1: Transitive merge across an already-merged cell, then split
      await cell(0, 0).click()
      await expect.poll(() => activeParaText(editorPage)).toBe('A1')
      await cell(0, 1).click({ modifiers: ['Shift'] })
      await expect(editorPage.locator('.doc-table .selectedCell')).toHaveCount(2)
      await cell(0, 0).click({ button: 'right' })
      await editorPage.getByRole('button', { name: 'Merge Cells', exact: true }).click()
      await expect(cell(0, 0)).toHaveAttribute('colspan', '2')

      // Select merged (0,0) [colspan=2] and bottom-left (1,0) -> rectangle covers (0,0), (1,0), (1,1) = 3 DOM cells
      await cell(0, 0).click()
      await expect.poll(() => activeParaText(editorPage)).toMatch(/^(A1|B1)$/)
      await cell(1, 0).click({ modifiers: ['Shift'] })
      await expect(editorPage.locator('.doc-table .selectedCell')).toHaveCount(3)
      await cell(0, 0).click({ button: 'right' })
      const mergeBtn = editorPage.getByRole('button', { name: 'Merge Cells', exact: true })
      await expect(mergeBtn).toBeEnabled()
      await mergeBtn.click()
      await expect(cell(0, 0)).toHaveAttribute('colspan', '2')
      await expect(cell(0, 0)).toHaveAttribute('rowspan', '2')
      const mergedText = (await cell(0, 0).textContent()) ?? ''
      expect(mergedText).toContain('A1')
      expect(mergedText).toContain('B1')
      expect(mergedText).toContain('A2')
      expect(mergedText).toContain('B2')

      // Split merged cell cleanly via Ribbon Split Cells dialog (2x2)
      await cell(0, 0).click()
      await editorPage.locator('.ribbon-tab', { hasText: 'Table Layout' }).click()
      await editorPage.getByRole('button', { name: 'Split Cells', exact: true }).click()
      const splitModal = editorPage.locator('.modal.split-cells-dialog')
      await expect(splitModal).toBeVisible()
      await splitModal.getByLabel('Number of columns').fill('2')
      await splitModal.getByLabel('Number of rows').fill('2')
      await splitModal.getByRole('button', { name: 'OK' }).click()
      await expect(splitModal).toBeHidden()
      expect(await rowCount(editorPage)).toBe(3)
      expect((await cell(0, 0).getAttribute('colspan')) ?? '1').toBe('1')
      expect((await cell(0, 0).getAttribute('rowspan')) ?? '1').toBe('1')

      // Undo back to clean 3x3 grid
      await editorPage.keyboard.press(`${MOD}+z`) // undo split
      await editorPage.keyboard.press(`${MOD}+z`) // undo transitive merge
      await editorPage.keyboard.press(`${MOD}+z`) // undo horizontal merge
      expect(await rowTexts(editorPage, 0)).toEqual(['A1', 'B1', 'C1'])

      // --- P1c.2: Two consecutive table ops <100ms apart undo/redo independently
      await cell(1, 1).click()
      await expect.poll(() => activeParaText(editorPage)).toBe('B2')
      const tableLayoutTab = editorPage.locator('.ribbon-tab', { hasText: 'Table Layout' })
      if (!(await tableLayoutTab.evaluate((el) => el.classList.contains('active')))) {
        await tableLayoutTab.click()
      }
      await editorPage.getByRole('button', { name: 'Insert Below' }).click()
      await editorPage.getByRole('button', { name: 'Insert Right' }).click()
      expect(await rowCount(editorPage)).toBe(4)
      expect((await rowTexts(editorPage, 0)).length).toBe(4)

      await editorPage.keyboard.press(`${MOD}+z`)
      expect((await rowTexts(editorPage, 0)).length).toBe(3)
      expect(await rowCount(editorPage)).toBe(4)

      await editorPage.keyboard.press(`${MOD}+z`)
      expect(await rowCount(editorPage)).toBe(3)

      await editorPage.keyboard.press(`${MOD}+Shift+z`)
      expect(await rowCount(editorPage)).toBe(4)
      expect((await rowTexts(editorPage, 0)).length).toBe(3)
    } finally {
      await closeAndSaveVideo(launched, 'docs-table-word-p1')
    }
  })

  test('P1d: merged colspan + rowspan save to OOXML gridSpan/vMerge and reopen intact', async () => {
    test.setTimeout(180_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-table-word-p1-roundtrip',
      openFile: docPath,
    })
    let reopened: Awaited<ReturnType<typeof launchShell>> | null = null
    try {
      const editorPage = await waitForPageWithUrl(launched.app, '://docs/')
      await editorPage.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      const table = editorPage.locator('.doc-page .doc-table').first()
      const cell = (r: number, c: number) =>
        table.locator('tr:not(.page-gap-table)').nth(r).locator('td, th').nth(c)

      // Horizontal merge (0,0):(0,1) -> colspan=2
      await cell(0, 0).click()
      await expect.poll(() => activeParaText(editorPage)).toBe('A1')
      await cell(0, 1).click({ modifiers: ['Shift'] })
      await expect(editorPage.locator('.doc-table .selectedCell')).toHaveCount(2)
      await cell(0, 0).click({ button: 'right' })
      await editorPage.getByRole('button', { name: 'Merge Cells', exact: true }).click()
      await expect(cell(0, 0)).toHaveAttribute('colspan', '2')

      // Vertical merge (1,2):(2,2) -> rowspan=2
      await cell(1, 2).click()
      await expect.poll(() => activeParaText(editorPage)).toBe('C2')
      await cell(2, 2).click({ modifiers: ['Shift'] })
      await expect(editorPage.locator('.doc-table .selectedCell')).toHaveCount(2)
      await cell(1, 2).click({ button: 'right' })
      await editorPage.getByRole('button', { name: 'Merge Cells', exact: true }).click()
      await expect(cell(1, 2)).toHaveAttribute('rowspan', '2')

      // Save via Cmd/Ctrl+S
      await editorPage.keyboard.press(`${MOD}+s`)
      await expect
        .poll(() => documentXml(docPath), { timeout: 15_000 })
        .toContain('<w:gridSpan w:val="2"/>')
      const savedXml = await documentXml(docPath)
      expect(savedXml).toContain('<w:vMerge w:val="restart"/>')
      expect(savedXml).toContain('<w:vMerge/>')
      await closeAndSaveVideo(launched, 'docs-table-word-p1-roundtrip')

      // Reopen saved .docx in a fresh Electron session
      reopened = await launchShell({
        onboardingSeen: true,
        videoDir: 'docs-table-word-p1-reopen',
        openFile: docPath,
      })
      const reopenPage = await waitForPageWithUrl(reopened.app, '://docs/')
      const rTable = reopenPage.locator('.doc-page .doc-table').first()
      await expect(rTable).toBeVisible()
      const rCell = (r: number, c: number) =>
        rTable.locator('tr:not(.page-gap-table)').nth(r).locator('td, th').nth(c)
      await expect(rCell(0, 0)).toHaveAttribute('colspan', '2')
      expect((await rCell(0, 0).textContent()) ?? '').toContain('A1')
      expect((await rCell(0, 0).textContent()) ?? '').toContain('B1')
      await expect(rCell(1, 2)).toHaveAttribute('rowspan', '2')
      expect((await rCell(1, 2).textContent()) ?? '').toContain('C2')
      expect((await rCell(1, 2).textContent()) ?? '').toContain('C3')
    } finally {
      if (reopened) await closeAndSaveVideo(reopened, 'docs-table-word-p1-reopen')
    }
  })
})
