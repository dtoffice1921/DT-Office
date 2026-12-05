import { afterEach, describe, expect, it } from 'vitest'

import {
  structuralDeleteFormulaError,
  structuralDeleteFormulaErrorSync,
} from '../src/renderer/plan-operations'
import type { WorkbookSharedFormulaGroup } from '../src/shared/desktop-api'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

/// The save aborts when a formula references only a deleted row/column span;
/// this apply-time precheck runs the same rewrite so the batch fails loud
/// with the workbook untouched instead of at ⌘S.

function state(overrides: Record<string, unknown> = {}): LazyWorkbookState {
  return {
    file: {
      sessionId: 'session-1',
      sheets: [
        { id: 'sh1', name: 'Data', rowCount: 100, columnCount: 26, pivotRanges: [] },
        { id: 'sh2', name: 'Other', rowCount: 100, columnCount: 26, pivotRanges: [] },
      ],
      visuals: [],
    },
    editJournal: {
      cells: new Map(),
      structuralOps: new Map(),
      sheets: { added: new Set(), removed: new Set() },
    },
    ...overrides,
  } as unknown as LazyWorkbookState
}

const workbook = {
  getSheets: () => [
    { getSheetId: () => 'sh1', getSheetName: () => 'Data' },
    { getSheetId: () => 'sh2', getSheetName: () => 'Other' },
  ],
}

function stubFormulas(
  bySheet: Record<string, string[]>,
  sharedGroups: Record<string, WorkbookSharedFormulaGroup[]> = {},
): void {
  ;(globalThis as { window?: unknown }).window = {
    desktopApi: {
      readWorkbookFormulas: async ({ sheetId }: { sheetId: string }) => ({
        cells: (bySheet[sheetId] ?? []).map((formula, i) => ({
          row: 6 + i,
          column: 0,
          formula,
        })),
        sharedGroups: sharedGroups[sheetId] ?? [],
        truncated: false,
        indexingComplete: true,
      }),
    },
  }
}

const delD = { op: 'delete_cols', sheetId: 'sh1', column: 'D', count: 1 } as const

afterEach(() => {
  delete (globalThis as { window?: unknown }).window
})

describe('structuralDeleteFormulaError (allows #REF! rewriting)', () => {
  it('allows deleting a column referenced by a formula (rewritten to #REF! on save)', async () => {
    stubFormulas({ sh1: ['=SUM($D$7:$D$9)'] })
    const error = await structuralDeleteFormulaError(state(), workbook, delD)
    expect(error).toBeNull()
  })

  it('allows deleting a column referenced by a shared-formula follower', async () => {
    stubFormulas(
      { sh1: [] },
      {
        sh1: [
          {
            si: 0,
            row: 0,
            column: 1,
            formula: '=SUM(C7:C9)',
            range: { startRow: 0, endRow: 0, startColumn: 1, endColumn: 2 },
          },
        ],
      },
    )
    const error = await structuralDeleteFormulaError(state(), workbook, delD)
    expect(error).toBeNull()
  })

  it('passes formulas that merely shift or shrink', async () => {
    stubFormulas({ sh1: ['=SUM(E7:E9)', '=SUM(C7:F9)'] })
    expect(await structuralDeleteFormulaError(state(), workbook, delD)).toBeNull()
  })

  it('allows deleting rows referenced by formulas', async () => {
    stubFormulas({ sh1: ['=SUM($A$9:$C$9)'] })
    const error = await structuralDeleteFormulaError(state(), workbook, {
      op: 'delete_rows',
      sheetId: 'sh1',
      row: 9,
      count: 1,
    })
    expect(error).toBeNull()
  })

  it('allows deleting rows with cross-sheet or surviving references', async () => {
    const delRow7 = { op: 'delete_rows', sheetId: 'sh1', row: 7, count: 1 } as const
    stubFormulas({ sh1: ['=B7*C7'] })
    expect(await structuralDeleteFormulaError(state(), workbook, delRow7)).toBeNull()
    stubFormulas({ sh1: ['=B7*C7', '=B7*C7'] })
    expect(await structuralDeleteFormulaError(state(), workbook, delRow7)).toBeNull()
    stubFormulas({ sh1: [], sh2: ['=Data!B7*Data!C7'] })
    expect(await structuralDeleteFormulaError(state(), workbook, delRow7)).toBeNull()
    stubFormulas({ sh1: ['=SUM(A1:A5)'] })
    const delA = { op: 'delete_cols', sheetId: 'sh1', column: 'A', count: 1 } as const
    expect(await structuralDeleteFormulaError(state(), workbook, delA)).toBeNull()
  })

  it('ignores shared-formula followers and journal formulas inside the deleted rows', async () => {
    stubFormulas(
      { sh1: [] },
      {
        sh1: [
          {
            si: 0,
            row: 1,
            column: 3,
            formula: '=B2*C2',
            range: { startRow: 1, endRow: 4, startColumn: 3, endColumn: 3 },
          },
        ],
      },
    )
    const journaled = state({
      editJournal: {
        cells: new Map([
          ['sh1', new Map([['2:4', { row: 2, column: 4, hasValue: true, formula: '=B3' }]])],
        ]),
        structuralOps: new Map(),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(
      await structuralDeleteFormulaError(journaled, workbook, {
        op: 'delete_rows',
        sheetId: 'sh1',
        row: 3,
        count: 2,
      }),
    ).toBeNull()
  })

  it('allows cross-sheet qualified references to deleted spans', async () => {
    stubFormulas({ sh1: [], sh2: ['=SUM(D7:D9)'] })
    expect(await structuralDeleteFormulaError(state(), workbook, delD)).toBeNull()
    stubFormulas({ sh1: [], sh2: ['=SUM(Data!$D$7:$D$9)'] })
    expect(await structuralDeleteFormulaError(state(), workbook, delD)).toBeNull()
  })

  it('allows deletion regardless of journal style or content entries', async () => {
    stubFormulas({ sh1: ['=SUM($D$7:$D$9)'] })
    const styled = state({
      editJournal: {
        cells: new Map([
          [
            'sh1',
            new Map([['6:0', { row: 6, column: 0, hasValue: false, style: { bold: true } }]]),
          ],
        ]),
        structuralOps: new Map(),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(await structuralDeleteFormulaError(styled, workbook, delD)).toBeNull()
    const overwritten = state({
      editJournal: {
        cells: new Map([
          ['sh1', new Map([['6:0', { row: 6, column: 0, hasValue: true, value: 1 }]])],
        ]),
        structuralOps: new Map(),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(await structuralDeleteFormulaError(overwritten, workbook, delD)).toBeNull()
  })

  it('allows session-written journal formulas referencing deleted columns', async () => {
    stubFormulas({ sh1: [] })
    const journaled = state({
      editJournal: {
        cells: new Map([
          ['sh1', new Map([['1:1', { row: 1, column: 1, formula: '=SUM($D$7:$D$9)' }]])],
        ]),
        structuralOps: new Map(),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(await structuralDeleteFormulaError(journaled, workbook, delD)).toBeNull()
  })

  it('returns null on unreliable/shifted index as well', async () => {
    stubFormulas({ sh1: ['=SUM($D$7:$D$9)'] })
    const shifted = state({
      editJournal: {
        cells: new Map(),
        structuralOps: new Map([['sh1', [{ kind: 'insert-rows', index: 0, count: 1 }]]]),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(await structuralDeleteFormulaError(shifted, workbook, delD)).toBeNull()
    ;(globalThis as { window?: { desktopApi: { readWorkbookFormulas: unknown } } }).window = {
      desktopApi: {
        readWorkbookFormulas: async () => ({
          cells: [],
          sharedGroups: [],
          truncated: true,
          indexingComplete: true,
        }),
      },
    }
    expect(await structuralDeleteFormulaError(state(), workbook, delD)).toBeNull()
  })
})

describe('structuralDeleteFormulaErrorSync (UI gate)', () => {
  function syncWorkbook(formulasBySheet: Record<string, string[][]>) {
    return {
      getSheets: () =>
        Object.keys(formulasBySheet).map((sheetId) => ({
          getSheetId: () => sheetId,
          getSheetName: () => (sheetId === 'sh1' ? 'Data' : 'Other'),
          getMaxRows: () => 20,
          getMaxColumns: () => 8,
          getRange: () => ({ getFormulas: () => formulasBySheet[sheetId] ?? [[]] }),
        })),
    }
  }

  it('returns null in full-load mode even when formulas reference the deleted column', () => {
    const wb = syncWorkbook({ sh1: [['', '=SUM($D$7:$D$9)']], sh2: [[]] })
    const full = state({ formulaMode: true })
    expect(structuralDeleteFormulaErrorSync(full, wb, delD)).toBeNull()
    const wbOk = syncWorkbook({ sh1: [['', '=SUM(E7:E9)']], sh2: [[]] })
    expect(structuralDeleteFormulaErrorSync(full, wbOk, delD)).toBeNull()
  })

  it('allows row deletes in full-load and streamed modes', () => {
    const perRow = Array.from({ length: 5 }, (_, row) => [
      '',
      '',
      '',
      row === 0 ? '' : row === 4 ? '=SUM(D2:D4)' : `=B${row + 1}*C${row + 1}`,
    ])
    const wb = syncWorkbook({ sh1: perRow, sh2: [[]] })
    const full = state({ formulaMode: true })
    const delRow3 = { op: 'delete_rows', sheetId: 'sh1', row: 3, count: 1 } as const
    expect(structuralDeleteFormulaErrorSync(full, wb, delRow3)).toBeNull()
    const streamed = state({
      formulaMode: false,
      formulaText: new Map([['sh1', new Map([['2:3', '=B3*C3']])]]),
      sharedFormulaGroups: new Map(),
    })
    expect(structuralDeleteFormulaErrorSync(streamed, wb, delRow3)).toBeNull()
    perRow[3]![3] = '=B3*C3'
    expect(
      structuralDeleteFormulaErrorSync(full, syncWorkbook({ sh1: perRow }), delRow3),
    ).toBeNull()
  })

  it('returns null after session structural edits', () => {
    const wb = syncWorkbook({ sh1: [['', '=SUM($D$7:$D$9)']], sh2: [[]] })
    const shifted = state({
      formulaMode: true,
      editJournal: {
        cells: new Map(),
        structuralOps: new Map([['sh1', [{ kind: 'insert-rows', index: 0, count: 1 }]]]),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(structuralDeleteFormulaErrorSync(shifted, wb, delD)).toBeNull()
    const streamedShifted = state({
      formulaMode: false,
      formulaText: new Map([['sh1', new Map([['6:0', '=SUM($D$7:$D$9)']])]]),
      sharedFormulaGroups: new Map(),
      editJournal: {
        cells: new Map(),
        structuralOps: new Map([['sh1', [{ kind: 'insert-rows', index: 0, count: 1 }]]]),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(structuralDeleteFormulaErrorSync(streamedShifted, wb, delD)).toBeNull()
  })

  it('returns null in streamed mode with harvested formulas', () => {
    const wb = syncWorkbook({ sh1: [[]], sh2: [[]] })
    const streamed = state({
      formulaMode: false,
      formulaText: new Map([['sh1', new Map([['6:0', '=SUM($D$7:$D$9)']])]]),
      sharedFormulaGroups: new Map(),
    })
    expect(structuralDeleteFormulaErrorSync(streamed, wb, delD)).toBeNull()
    const overwritten = state({
      formulaMode: false,
      formulaText: new Map([['sh1', new Map([['6:0', '=SUM($D$7:$D$9)']])]]),
      sharedFormulaGroups: new Map(),
      editJournal: {
        cells: new Map([
          ['sh1', new Map([['6:0', { row: 6, column: 0, hasValue: true, value: 1 }]])],
        ]),
        structuralOps: new Map(),
        sheets: { added: new Set(), removed: new Set() },
      },
    })
    expect(structuralDeleteFormulaErrorSync(overwritten, wb, delD)).toBeNull()
  })
})
