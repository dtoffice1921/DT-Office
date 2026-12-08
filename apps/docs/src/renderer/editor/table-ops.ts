import { closeHistory } from '@tiptap/pm/history'
import type { Fragment, Node as PmNode, Schema } from '@tiptap/pm/model'
import type { Command, EditorState, Transaction } from '@tiptap/pm/state'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import {
  CellSelection,
  TableMap,
  deleteColumn,
  deleteRow,
  deleteTable,
  isInTable,
  mergeCells,
  selectionCell,
  selectedRect,
} from '@tiptap/pm/tables'

function dispatchStructural(
  dispatch: ((tr: Transaction) => void) | undefined,
  tr: Transaction,
): void {
  dispatch?.(closeHistory(tr).scrollIntoView())
}
import { alignAttrFor, effectiveBidi } from './direction'
import { showToast } from '../components/toast-bus'
import { t } from '../i18n/locale'
import {
  columnWidthsPx,
  copyCellFormatting,
  insertColumnAt,
  insertRowAt,
  pctOf,
  reflowColumns,
} from '../ai/table-ops'
import { TRACK_IGNORE, activeTracking, revisionDateNow, withTrackMarker } from './revisions'

/** cells (by position in the table) covering grid columns [left, right) */
function columnCells(table: PmNode, map: TableMap, left: number, right: number): number[] {
  const seen = new Set<number>()
  for (let row = 0; row < map.height; row++)
    for (let col = left; col < right; col++) seen.add(map.map[row * map.width + col]!)
  return [...seen]
}

/** Word records a column insert as w:cellIns on each new cell */
function recordColumnInsert(
  tr: Transaction,
  tablePos: number,
  left: number,
  right: number,
  author: string,
): void {
  const table = tr.doc.nodeAt(tablePos)!
  const map = TableMap.get(table)
  const date = revisionDateNow()
  for (const pos of columnCells(table, map, left, right)) {
    const rect = map.findCell(pos)
    // a widened merged cell is not a new one
    if (rect.left < left || rect.right > right) continue
    const cell = table.nodeAt(pos)!
    tr.setNodeMarkup(tablePos + 1 + pos, undefined, {
      ...cell.attrs,
      cellRevision: { kind: 'ins', author, date },
      rawTcPr: withTrackMarker(
        cell.attrs.rawTcPr as string | null,
        'w:cellIns',
        'w:tcPr',
        author,
        date,
      ),
    })
  }
  tr.setMeta(TRACK_IGNORE, true)
}

/** Word keeps a tracked-deleted column visible: w:cellDel on each cell, its text struck */
function recordColumnDelete(
  state: EditorState,
  tablePos: number,
  left: number,
  right: number,
  author: string,
): Transaction | null {
  const table = state.doc.nodeAt(tablePos)!
  const map = TableMap.get(table)
  // a merged cell reaching into surviving columns cannot carry the deletion: it stays
  const cells = columnCells(table, map, left, right).filter((pos) => {
    const rect = map.findCell(pos)
    return rect.left >= left && rect.right <= right
  })
  if (cells.length === 0) return null
  const ownInsertion = (pos: number) => {
    const rev = table.nodeAt(pos)!.attrs.cellRevision as { kind?: string; author?: string } | null
    return rev?.kind === 'ins' && rev.author === author
  }
  if (cells.every(ownInsertion)) return null
  const date = revisionDateNow()
  const tr = state.tr.setMeta(TRACK_IGNORE, true)
  const del = state.schema.marks.del.create({ author, date })
  for (const pos of cells.sort((a, b) => b - a)) {
    const cell = table.nodeAt(pos)!
    const at = tablePos + 1 + pos
    tr.setNodeMarkup(at, undefined, {
      ...cell.attrs,
      cellRevision: { kind: 'del', author, date },
      rawTcPr: withTrackMarker(
        cell.attrs.rawTcPr as string | null,
        'w:cellDel',
        'w:tcPr',
        author,
        date,
      ),
    })
    tr.addMark(at + 1, at + cell.nodeSize - 1, del)
  }
  return tr
}

/** Word's Table menu operations that prosemirror-tables has no command for.
 *  Structural edits rebuild the whole table node from a placed-cell grid: a
 *  single replace step keeps colspan/rowspan bookkeeping in one place. */

interface GridCell {
  node: PmNode
  top: number
  left: number
  rowspan: number
  colspan: number
}

interface Grid {
  map: TableMap
  cells: GridCell[]
  rows: PmNode[]
}

const clamp = (n: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, Math.floor(n)))

/** split `total` into `parts` near-equal integers, the remainder going to the first ones */
const partition = (total: number, parts: number): number[] =>
  Array.from({ length: parts }, (_, i) => Math.floor(total / parts) + (i < total % parts ? 1 : 0))

function gridOf(table: PmNode): Grid {
  const map = TableMap.get(table)
  const cells: GridCell[] = []
  const seen = new Set<number>()
  for (const pos of map.map) {
    if (seen.has(pos)) continue
    seen.add(pos)
    const r = map.findCell(pos)
    cells.push({
      node: table.nodeAt(pos)!,
      top: r.top,
      left: r.left,
      rowspan: r.bottom - r.top,
      colspan: r.right - r.left,
    })
  }
  const rows: PmNode[] = []
  table.forEach((row) => rows.push(row))
  return { map, cells, rows }
}

function buildTable(
  table: PmNode,
  rows: PmNode[],
  cells: GridCell[],
  attrs: Record<string, unknown> = table.attrs,
): PmNode {
  const byRow: GridCell[][] = rows.map(() => [])
  for (const c of cells) byRow[c.top]?.push(c)
  return table.type.create(
    attrs,
    rows.map((row, i) =>
      row.type.create(
        row.attrs,
        byRow[i]
          .sort((a, b) => a.left - b.left)
          .map((c) =>
            c.node.type.create(
              { ...c.node.attrs, colspan: c.colspan, rowspan: c.rowspan },
              c.node.content,
            ),
          ),
      ),
    ),
  )
}

/** an empty paragraph shaped like the cell's first one (Word keeps the paragraph format) */
function blankCellContent(schema: Schema, like: PmNode): Fragment | PmNode {
  const first = like.firstChild
  const attrs =
    first?.type.name === 'docParagraph' ? { ...first.attrs, docxIndex: null } : { docxIndex: null }
  return schema.nodes.docParagraph.create(attrs)
}

function cellWidths(cell: GridCell): number[] | null {
  const w = cell.node.attrs.colwidth as number[] | null
  return Array.isArray(w) && w.length === cell.colspan && w.every((v) => v > 0) ? w : null
}

const blankRowAttrs = (row: PmNode): Record<string, unknown> => ({
  ...row.attrs,
  heightTwips: null,
  heightRule: null,
  repeatHeader: false,
  repeatHeaderEdited: false,
  // the copied cantSplit has no raw trPr behind it: mark it edited so the save writes it
  cantSplitEdited: true,
  rawTrPr: null,
  rowRevision: null,
})

/**
 * Split the cell covering (row, col) into R×C cells. Extra columns widen the
 * grid inside the cell's span (other rows' cells spanning it grow their
 * colspan and keep their width); extra rows are inserted after the cell's
 * bottom edge (neighbours ending there grow their rowspan).
 */
export function splitGridCell(
  table: PmNode,
  at: { row: number; col: number },
  rowsN: number,
  colsN: number,
): {
  table: PmNode
  focus: { top: number; left: number }
  remapCell: (position: { row: number; col: number }) => { row: number; col: number }
} | null {
  const R = clamp(rowsN, 1, 50)
  const C = clamp(colsN, 1, 50)
  const g = gridOf(table)
  const T = g.cells.find(
    (c) =>
      c.top <= at.row &&
      at.row < c.top + c.rowspan &&
      c.left <= at.col &&
      at.col < c.left + c.colspan,
  )
  if (!T || T.node.attrs.gridGap || (R === 1 && C === 1)) return null
  const { colspan: cs, rowspan: rs } = T

  // ---- columns: k[i] new grid columns per old column i of the cell's span
  const extraCols = Math.max(0, C - cs)
  const k = extraCols > 0 ? partition(C, cs) : Array.from({ length: cs }, () => 1)
  const prefix = (i: number) => k.slice(0, i).reduce((a, b) => a + b, 0)
  const newCol = (x: number) =>
    x <= T.left ? x : x < T.left + cs ? T.left + prefix(x - T.left) : x + extraCols
  const remapWidths = (cell: GridCell): number[] | null => {
    const w = cellWidths(cell)
    if (!w) return null
    const out: number[] = []
    for (let x = cell.left; x < cell.left + cell.colspan; x++) {
      const inSpan = x >= T.left && x < T.left + cs
      const kk = inSpan ? k[x - T.left] : 1
      for (let j = 0; j < kk; j++) out.push(w[x - cell.left] / kk)
    }
    return out
  }
  const placed: GridCell[] = g.cells
    .filter((c) => c !== T)
    .map((c) => {
      const left = newCol(c.left)
      const colspan = newCol(c.left + c.colspan) - left
      const colwidth = remapWidths(c)
      const node =
        colwidth || c.node.attrs.colwidth
          ? c.node.type.create({ ...c.node.attrs, colwidth }, c.node.content)
          : c.node
      return { ...c, node, left, colspan }
    })

  // ---- rows
  const extraRows = Math.max(0, R - rs)
  const insertAt = T.top + rs
  const rows = [...g.rows]
  for (let i = 0; i < extraRows; i++) {
    const template = g.rows[insertAt - 1]
    rows.splice(insertAt, 0, template.type.create(blankRowAttrs(template)))
  }
  for (const c of placed) {
    if (c.top >= insertAt) c.top += extraRows
    else if (c.top + c.rowspan >= insertAt) c.rowspan += extraRows
  }

  // ---- the pieces
  const spans = partition(Math.max(cs, C), C)
  const heights = partition(Math.max(rs, R), R)
  const tW = cellWidths(T)
  const regionWidths = tW
    ? k.flatMap((kk, i) => Array.from({ length: kk }, () => tW[i] / kk))
    : null
  const blank = blankCellContent(table.type.schema, T.node)
  let top = T.top
  for (let ri = 0; ri < R; ri++) {
    let left = T.left
    let cursor = 0
    for (let ci = 0; ci < C; ci++) {
      const span = spans[ci]
      const colwidth = regionWidths ? regionWidths.slice(cursor, cursor + span) : null
      const node = T.node.type.create(
        { ...T.node.attrs, colwidth },
        ri === 0 && ci === 0 ? T.node.content : blank,
      )
      placed.push({ node, top, left, rowspan: heights[ri], colspan: span })
      left += span
      cursor += span
    }
    top += heights[ri]
  }

  const attrs = { ...table.attrs }
  const pct = table.attrs.colWidthsPct as number[] | null
  if (pct && pct.length === g.map.width) {
    attrs.colWidthsPct = pct.flatMap((p, x) =>
      x >= T.left && x < T.left + cs
        ? Array.from({ length: k[x - T.left] }, () => p / k[x - T.left])
        : [p],
    )
  }
  return {
    table: buildTable(table, rows, placed, attrs),
    focus: { top: T.top, left: T.left },
    remapCell: ({ row, col }) => ({
      row: row >= insertAt ? row + extraRows : row,
      col: newCol(col),
    }),
  }
}

function caretIntoCell(
  tr: Transaction,
  tablePos: number,
  table: PmNode,
  top: number,
  left: number,
) {
  const map = TableMap.get(table)
  if (top < 0 || top >= map.height || left < 0 || left >= map.width) return
  const rowStart = top * map.width
  let col = -1
  for (let c = left; c < map.width; c++) {
    const node = tr.doc.nodeAt(tablePos + 1 + map.map[rowStart + c])
    if (node && !node.attrs.gridGap) {
      col = c
      break
    }
  }
  if (col === -1) {
    for (let c = left - 1; c >= 0; c--) {
      const node = tr.doc.nodeAt(tablePos + 1 + map.map[rowStart + c])
      if (node && !node.attrs.gridGap) {
        col = c
        break
      }
    }
  }
  const targetCol = col === -1 ? left : col
  const pos = tablePos + 1 + map.map[rowStart + targetCol]
  tr.setSelection(TextSelection.near(tr.doc.resolve(pos + 1)))
}

function expandMergedRect(
  map: TableMap,
  initial: { top: number; left: number; bottom: number; right: number },
): { top: number; left: number; bottom: number; right: number } {
  let { top, left, bottom, right } = initial
  let changed = true
  while (changed) {
    changed = false
    for (let r = top; r < bottom; r++) {
      for (let c = left; c < right; c++) {
        const cellPos = map.map[r * map.width + c]
        if (cellPos === undefined) continue
        const cr = map.findCell(cellPos)
        if (cr.top < top) {
          top = cr.top
          changed = true
        }
        if (cr.bottom > bottom) {
          bottom = cr.bottom
          changed = true
        }
        if (cr.left < left) {
          left = cr.left
          changed = true
        }
        if (cr.right > right) {
          right = cr.right
          changed = true
        }
      }
    }
  }
  return { top, left, bottom, right }
}

/**
 * Word-like merge: transitively expand partial overlap across already-merged cells
 * into a closed rectangle, reject omitted DOCX gridGap cells, and seal undo boundary.
 */
export const mergeTableCells: Command = (state, dispatch) => {
  const { selection } = state
  if (!(selection instanceof CellSelection)) return false
  const rect = selectedRect(state)
  const exp = expandMergedRect(rect.map, rect)
  const distinct = new Set<number>()
  let hasGap = false
  for (let r = exp.top; r < exp.bottom; r++) {
    for (let c = exp.left; c < exp.right; c++) {
      const rel = rect.map.map[r * rect.map.width + c]
      if (rel === undefined || distinct.has(rel)) continue
      distinct.add(rel)
      const node = state.doc.nodeAt(rect.tableStart + rel)
      if (!node || node.attrs.gridGap) hasGap = true
    }
  }
  if (hasGap || distinct.size < 2) return false
  const anchorPos = rect.tableStart + rect.map.map[exp.top * rect.map.width + exp.left]
  const headPos =
    rect.tableStart + rect.map.map[(exp.bottom - 1) * rect.map.width + (exp.right - 1)]
  const expandedSel = CellSelection.create(state.doc, anchorPos, headPos)
  const expandedState = expandedSel.eq(selection)
    ? state
    : state.apply(state.tr.setSelection(expandedSel))
  if (!dispatch) return mergeCells(expandedState)
  const captured: { tr?: Transaction } = {}
  if (!mergeCells(expandedState, (t) => (captured.tr = t)) || !captured.tr) return false
  dispatchStructural(dispatch, captured.tr)
  return true
}

/** Split Cells… dialog: the selection's top-left cell (or the merged selection) becomes rows × cols */
export function splitCellsInto(rows: number, cols: number, mergeFirst: boolean): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    const tablePos = rect.tableStart - 1
    let tr = state.tr
    // a caret inside an already merged cell also spans several grid columns: only a
    // real multi-cell selection is merged first
    const sel = state.selection
    if (mergeFirst && sel instanceof CellSelection && sel.ranges.length > 1) {
      const captured: { tr?: Transaction } = {}
      if (!mergeTableCells(state, (t) => (captured.tr = t)) || !captured.tr) return false
      tr = captured.tr
    }
    const table = tr.doc.nodeAt(tablePos)
    if (!table) return false
    // Split from bottom-right and update the coordinates of cells still to split:
    // inserting a grid column also shifts cells in rows above the edited cell.
    const targets: Array<{ row: number; col: number }> = []
    if (sel instanceof CellSelection && !tr.docChanged) {
      const map = TableMap.get(table)
      const seen = new Set<number>()
      for (let r = rect.top; r < rect.bottom; r++) {
        for (let c = rect.left; c < rect.right; c++) {
          const pos = map.map[r * map.width + c]
          if (seen.has(pos)) continue
          seen.add(pos)
          const cellRect = map.findCell(pos)
          targets.push({ row: cellRect.top, col: cellRect.left })
        }
      }
      targets.sort((a, b) => a.row - b.row || a.col - b.col)
    } else {
      targets.push({ row: rect.top, col: rect.left })
    }
    let current = table
    let focus: { top: number; left: number } | null = null
    while (targets.length) {
      const target = targets.pop()!
      const result = splitGridCell(current, target, rows, cols)
      if (!result) continue
      current = result.table
      focus = result.focus
      for (let i = 0; i < targets.length; i++) targets[i] = result.remapCell(targets[i])
    }
    if (!focus || current === table) return false
    tr.replaceWith(tablePos, tablePos + table.nodeSize, current)
    caretIntoCell(tr, tablePos, current, focus.top, focus.left)
    dispatchStructural(dispatch, tr)
    return true
  }
}

/** Split Table: the selection's first row starts a new table, an empty paragraph between */
export function splitTableAtSelection(): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    const row = rect.top
    if (row <= 0) return false
    const { table } = rect
    const tablePos = rect.tableStart - 1
    const g = gridOf(table)
    const schema = table.type.schema
    const upper: GridCell[] = []
    const lower: GridCell[] = []
    for (const c of g.cells) {
      const bottom = c.top + c.rowspan
      if (bottom <= row) upper.push(c)
      else if (c.top >= row) lower.push({ ...c, top: c.top - row })
      else {
        // a merge crossing the cut: the lower part becomes an empty cell
        upper.push({ ...c, rowspan: row - c.top })
        lower.push({
          node: c.node.type.create(c.node.attrs, blankCellContent(schema, c.node)),
          top: 0,
          left: c.left,
          rowspan: bottom - row,
          colspan: c.colspan,
        })
      }
    }
    const upperTable = buildTable(table, g.rows.slice(0, row), upper)
    // formatting (style, borders, widths) carries over like Word; identity does not:
    // the lower table is a new block with no alt text of its own
    const lowerTable = buildTable(table, g.rows.slice(row), lower, {
      ...table.attrs,
      docxIndex: null,
      sdtShell: null,
      blockRevision: null,
      originalStructure: null,
      originalFormatting: null,
      tblCaption: null,
      tblDescription: null,
      tblAltEdited: false,
    })
    const gap = schema.nodes.docParagraph.create()
    const tr = state.tr.replaceWith(tablePos, tablePos + table.nodeSize, [
      upperTable,
      gap,
      lowerTable,
    ])
    caretIntoCell(tr, tablePos + upperTable.nodeSize + gap.nodeSize, lowerTable, 0, 0)
    dispatchStructural(dispatch, tr)
    return true
  }
}

/** rows of a multi-row selection, else the whole table */
function rowRange(rect: ReturnType<typeof selectedRect>): [number, number] {
  return rect.bottom - rect.top > 1 ? [rect.top, rect.bottom] : [0, rect.map.height]
}

function zoomOf(view: EditorView): number {
  const zoomEl = view.dom.closest('.doc-zoom') as HTMLElement | null
  return zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
}

/** Distribute Rows Evenly: the selected rows (or all) take their measured average height */
export function distributeRowsEvenly(view: EditorView): boolean {
  const { state } = view
  if (!isInTable(state)) return false
  const rect = selectedRect(state)
  const [from, to] = rowRange(rect)
  const offsets: number[] = []
  rect.table.forEach((_row, offset) => offsets.push(rect.tableStart + offset))
  const zoom = zoomOf(view)
  const heights: number[] = []
  for (let i = from; i < to; i++) {
    const dom = view.nodeDOM(offsets[i])
    if (dom instanceof HTMLElement) heights.push(dom.getBoundingClientRect().height / zoom)
  }
  const avgPx = heights.reduce((a, b) => a + b, 0) / Math.max(1, heights.length)
  if (!(avgPx > 0)) return false
  const twips = Math.round(avgPx * 15)
  let tr = state.tr
  for (let i = from; i < to; i++) {
    const row = rect.table.child(i)
    tr = tr.setNodeMarkup(offsets[i], undefined, {
      ...row.attrs,
      heightTwips: twips,
      heightRule: 'atLeast',
    })
  }
  view.dispatch(tr)
  return true
}

function insertFormattedRows(
  tr: Transaction,
  tablePos: number,
  at: number,
  count: number,
  refIndex: number,
): boolean {
  const ref = tr.doc.nodeAt(tablePos)!.child(refIndex)
  try {
    for (let i = 0; i < count; i++) insertRowAt(tr, tablePos, at)
  } catch {
    // Every column at the insertion row is covered by a vertical merge.
    return false
  }
  copyCellFormatting(
    tr,
    tablePos,
    (r) => r.top >= at && r.top < at + count && r.bottom === r.top + 1,
    (r) => [refIndex >= at ? refIndex + count : refIndex, r.left],
  )
  tr.doc.nodeAt(tablePos)!.forEach((row, offset, index) => {
    if (index < at || index >= at + count) return
    tr.setNodeMarkup(tablePos + 1 + offset, undefined, {
      ...row.attrs,
      heightTwips: ref.attrs.heightTwips,
      heightRule: ref.attrs.heightRule,
      cantSplit: ref.attrs.cantSplit,
      cantSplitEdited: !!ref.attrs.cantSplit,
    })
  })
  return true
}

/** Insert N rows above/below or N columns left/right of the selection; new columns
 *  take the neighbouring column's width and the grid is refitted to the content box */
export function insertRowsOrColumns(
  count: number | null,
  where: 'above' | 'below' | 'left' | 'right',
  maxWidthPx: number,
): Command {
  return (state, dispatch) => {
    const { selection } = state
    const wholeTable = selection instanceof NodeSelection && selection.node.type.name === 'docTable'
    if (!wholeTable && !isInTable(state)) return false
    const map = wholeTable ? TableMap.get(selection.node) : null
    const rect =
      wholeTable && map
        ? {
            table: selection.node,
            tableStart: selection.from + 1,
            map,
            top: 0,
            bottom: map.height,
            left: 0,
            right: map.width,
          }
        : selectedRect(state)
    const tablePos = rect.tableStart - 1
    const tr = state.tr
    const rows = where === 'above' || where === 'below'
    const selectedCount =
      selection instanceof CellSelection && selection.ranges.length > 1
        ? rows
          ? rect.bottom - rect.top
          : rect.right - rect.left
        : 1
    const n = count === null ? selectedCount : clamp(count, 1, 100)
    if (rows) {
      const at = where === 'above' ? rect.top : rect.bottom
      const refIndex = where === 'above' ? rect.top : rect.bottom - 1
      if (!insertFormattedRows(tr, tablePos, at, n, refIndex)) return false
      dispatchStructural(dispatch, tr)
      return true
    }
    const at = where === 'left' ? rect.left : rect.right
    const ref = where === 'left' ? rect.left : rect.right - 1
    const widths = columnWidthsPx(rect.table, rect.map)
    const pct = pctOf(rect.table, rect.map, widths)
    const newWidths = widths ? [...widths] : null
    const newPct = [...pct]
    for (let i = 0; i < n; i++) {
      insertColumnAt(tr, tablePos, at + i)
      newWidths?.splice(at + i, 0, widths![ref])
      newPct.splice(at + i, 0, pct[ref])
    }
    copyCellFormatting(
      tr,
      tablePos,
      (r) => r.left >= at && r.left < at + n && r.right === r.left + 1,
      (r) => [r.top, where === 'left' ? at + n : at - 1],
    )
    const total = newWidths?.reduce((sum, w) => sum + w, 0) ?? 0
    // over-wide grids shrink proportionally into the content box (Word keeps the page width)
    const fitted =
      newWidths && total > maxWidthPx ? newWidths.map((w) => (w * maxWidthPx) / total) : newWidths
    reflowColumns(tr, tablePos, fitted, newPct)
    const track = activeTracking(state)
    if (track) recordColumnInsert(tr, tablePos, at, at + n, track.author)
    dispatchStructural(dispatch, tr)
    return true
  }
}

/** Insert a formatted row at border boundary index `atRow` (0..rowCount) for + hover handles. */
export function insertRowAtBoundary(tablePos: number, atRow: number): Command {
  return (state, dispatch) => {
    const table =
      tablePos >= 0 && tablePos < state.doc.content.size ? state.doc.nodeAt(tablePos) : null
    if (!table || table.type.name !== 'docTable') return false
    if (atRow < 0 || atRow > table.childCount || table.childCount === 0) return false
    const refIndex = Math.min(table.childCount - 1, Math.max(0, atRow > 0 ? atRow - 1 : 0))
    const tr = state.tr
    if (!insertFormattedRows(tr, tablePos, atRow, 1, refIndex)) return false
    const updated = tr.doc.nodeAt(tablePos)
    if (updated) caretIntoCell(tr, tablePos, updated, Math.min(atRow, updated.childCount - 1), 0)
    dispatchStructural(dispatch, tr)
    return true
  }
}

/** Insert a formatted column at border boundary index `atCol` (0..colCount) for + hover handles. */
export function insertColumnAtBoundary(
  tablePos: number,
  atCol: number,
  maxWidthPx: number,
): Command {
  return (state, dispatch) => {
    const table =
      tablePos >= 0 && tablePos < state.doc.content.size ? state.doc.nodeAt(tablePos) : null
    if (!table || table.type.name !== 'docTable') return false
    const map = TableMap.get(table)
    if (atCol < 0 || atCol > map.width || map.width === 0) return false
    const ref = Math.min(map.width - 1, Math.max(0, atCol > 0 ? atCol - 1 : 0))
    const widths = columnWidthsPx(table, map)
    const pct = pctOf(table, map, widths)
    const tr = state.tr
    try {
      insertColumnAt(tr, tablePos, atCol)
    } catch {
      return false
    }
    const refCol = atCol === 0 ? 1 : atCol - 1
    copyCellFormatting(
      tr,
      tablePos,
      (r) => r.left === atCol && r.right === atCol + 1,
      (r) => [r.top, refCol],
    )
    const newWidths = widths ? [...widths] : null
    newWidths?.splice(atCol, 0, widths![ref])
    const newPct = [...pct]
    newPct.splice(atCol, 0, pct[ref])
    const total = newWidths?.reduce((sum, w) => sum + w, 0) ?? 0
    const fitted =
      newWidths && total > maxWidthPx ? newWidths.map((w) => (w * maxWidthPx) / total) : newWidths
    reflowColumns(tr, tablePos, fitted, newPct)
    const track = activeTracking(state)
    if (track) recordColumnInsert(tr, tablePos, atCol, atCol + 1, track.author)
    const updated = tr.doc.nodeAt(tablePos)
    if (updated) caretIntoCell(tr, tablePos, updated, 0, Math.min(atCol, map.width))
    dispatchStructural(dispatch, tr)
    return true
  }
}

/** Delete the whole table around the selection with an independent undo boundary. */
export const deleteWholeTable: Command = (state, dispatch) => {
  const captured: { tr?: Transaction } = {}
  if (!deleteTable(state, (t) => (captured.tr = t)) || !captured.tr) return false
  dispatchStructural(dispatch, captured.tr)
  return true
}

/** Delete Columns: prosemirror-tables removes the cells but leaves the table's
 *  width grid untouched, so the surviving columns inherit the deleted columns'
 *  shares and the layout shifts (public issue #2231). Word keeps the surviving
 *  columns' widths: drop the deleted columns' entries and reflow — a px grid
 *  shrinks the table by the deleted width, a percentage grid renormalizes onto
 *  the survivors. */
export const deleteTableColumn: Command = (state, dispatch) => {
  if (!isInTable(state)) return false
  const rect = selectedRect(state)
  const tablePos = rect.tableStart - 1
  const track = activeTracking(state)
  const recorded = track && recordColumnDelete(state, tablePos, rect.left, rect.right, track.author)
  if (recorded) {
    dispatchStructural(dispatch, recorded)
    return true
  }
  if (rect.left === 0 && rect.right === rect.map.width) {
    if (rect.map.width > 1 && state.selection.ranges.length === 1) return false
    return deleteWholeTable(state, dispatch)
  }
  const widths = columnWidthsPx(rect.table, rect.map)
  const pct = pctOf(rect.table, rect.map, widths)
  const captured: { tr?: Transaction } = {}
  if (!deleteColumn(state, (t) => (captured.tr = t)) || !captured.tr) return false
  const tr = captured.tr
  if (!tr.doc.nodeAt(tablePos)) return false
  // the grid lost [rect.left, rect.right): reflowColumns re-derives every
  // cell's px slice and renormalizes the table's shares over the survivors
  const keep = (col: number) => col < rect.left || col >= rect.right
  reflowColumns(
    tr,
    tablePos,
    widths ? widths.filter((_, col) => keep(col)) : null,
    pct.filter((_, col) => keep(col)),
  )
  dispatchStructural(dispatch, tr)
  return true
}

export const deleteTableRows: Command = (state, dispatch) => {
  if (!isInTable(state)) return false
  const rect = selectedRect(state)
  if (rect.top === 0 && rect.bottom === rect.map.height) {
    if (rect.map.height > 1 && state.selection.ranges.length === 1) return false
    return deleteWholeTable(state, dispatch)
  }
  const captured: { tr?: Transaction } = {}
  if (!deleteRow(state, (t) => (captured.tr = t)) || !captured.tr) return false
  dispatchStructural(dispatch, captured.tr)
  return true
}

export type DeleteCellsMode = 'shiftLeft' | 'shiftUp' | 'row' | 'column'

/** shifting cells needs a plain grid: merged cells would leave holes Word refuses too */
export function canShiftCells(state: EditorState): boolean {
  if (!isInTable(state)) return false
  const rect = selectedRect(state)
  return gridOf(rect.table).cells.every((c) => c.colspan === 1 && c.rowspan === 1)
}

/** Delete Cells… dialog */
export function deleteCells(mode: DeleteCellsMode): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    if (mode === 'row') return deleteTableRows(state, dispatch)
    if (mode === 'column') return deleteTableColumn(state, dispatch)
    if (!canShiftCells(state)) return false
    const rect = selectedRect(state)
    const { table } = rect
    const tablePos = rect.tableStart - 1
    const g = gridOf(table)
    const schema = table.type.schema
    const doomed = new Set<GridCell>()
    for (const c of g.cells) {
      if (c.top >= rect.top && c.top < rect.bottom && c.left >= rect.left && c.left < rect.right)
        doomed.add(c)
    }
    if (doomed.size === 0) return false
    const width = rect.right - rect.left
    const height = rect.bottom - rect.top
    const placed: GridCell[] = []
    if (mode === 'shiftLeft') {
      // the row shortens; a borderless placeholder keeps the grid rectangular (saves as w:gridAfter)
      for (const c of g.cells) {
        if (doomed.has(c)) continue
        const inRows = c.top >= rect.top && c.top < rect.bottom
        placed.push(inRows && c.left >= rect.right ? { ...c, left: c.left - width } : c)
      }
      for (let r = rect.top; r < rect.bottom; r++) {
        for (let i = 0; i < width; i++) {
          const gone = [...doomed].find((c) => c.top === r && c.left === rect.left + i)!
          placed.push({
            node: gone.node.type.create(
              { ...gone.node.attrs, gridGap: true, fill: null, borders: null },
              blankCellContent(schema, gone.node),
            ),
            top: r,
            left: g.map.width - width + i,
            rowspan: 1,
            colspan: 1,
          })
        }
      }
    } else {
      for (const c of g.cells) {
        if (doomed.has(c)) continue
        const inCols = c.left >= rect.left && c.left < rect.right
        placed.push(inCols && c.top >= rect.bottom ? { ...c, top: c.top - height } : c)
      }
      for (let col = rect.left; col < rect.right; col++) {
        for (let i = 0; i < height; i++) {
          const last = g.cells.find((c) => c.left === col && c.top === g.map.height - 1)!
          placed.push({
            node: last.node.type.create(last.node.attrs, blankCellContent(schema, last.node)),
            top: g.map.height - height + i,
            left: col,
            rowspan: 1,
            colspan: 1,
          })
        }
      }
    }
    // rows left with placeholders only are gone (Word deletes them); an emptied
    // table becomes a paragraph, so the save never writes a w:tr without a w:tc
    const liveRows = new Set(placed.filter((c) => !c.node.attrs.gridGap).map((c) => c.top))
    if (liveRows.size === 0) {
      dispatchStructural(
        dispatch,
        state.tr.replaceWith(
          tablePos,
          tablePos + table.nodeSize,
          schema.nodes.docParagraph.create(),
        ),
      )
      return true
    }
    const keep = g.rows.map((_, i) => i).filter((i) => liveRows.has(i))
    const rowIndex = new Map(keep.map((from, to) => [from, to]))
    const kept = placed
      .filter((c) => liveRows.has(c.top))
      .map((c) => ({ ...c, top: rowIndex.get(c.top)! }))
    const next = buildTable(
      table,
      keep.map((i) => g.rows[i]),
      kept,
    )
    const tr = state.tr.replaceWith(tablePos, tablePos + table.nodeSize, next)
    caretIntoCell(
      tr,
      tablePos,
      next,
      Math.min(rect.top, keep.length - 1),
      Math.min(rect.left, g.map.width - 1),
    )
    dispatchStructural(dispatch, tr)
    return true
  }
}

/** every distinct cell in the selection rect: [pos of the cell node, node] */
function selectedCells(state: EditorState): Array<[number, PmNode]> {
  const rect = selectedRect(state)
  const out: Array<[number, PmNode]> = []
  const seen = new Set<number>()
  for (let row = rect.top; row < rect.bottom; row++) {
    for (let col = rect.left; col < rect.right; col++) {
      const cellPos = rect.map.map[row * rect.map.width + col]
      if (seen.has(cellPos)) continue
      seen.add(cellPos)
      const node = state.doc.nodeAt(rect.tableStart + cellPos)
      if (node && !node.attrs.gridGap) out.push([rect.tableStart + cellPos, node])
    }
  }
  return out
}

export type CellVAlign = 'top' | 'center' | 'bottom'
export type CellHAlign = 'left' | 'center' | 'right'

/** Word's 9-way cell alignment: w:vAlign on the cell plus w:jc on its paragraphs */
export function setCellAlignment(v: CellVAlign, h: CellHAlign): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    let tr = state.tr
    for (const [pos, cell] of selectedCells(state)) {
      tr = tr.setNodeMarkup(pos, undefined, { ...cell.attrs, vAlign: v === 'top' ? null : v })
      cell.forEach((child, offset) => {
        if (child.type.name !== 'docParagraph' && child.type.name !== 'docListItem') return
        tr = tr.setNodeMarkup(pos + 1 + offset, undefined, {
          ...child.attrs,
          align: alignAttrFor(h, effectiveBidi(child.attrs)),
        })
      })
    }
    dispatch?.(tr)
    return true
  }
}

export type CellTextDirection = 'lrTb' | 'tbRl' | 'btLr'

export function setCellTextDirection(dir: CellTextDirection): Command {
  return setCellProps({ textDirection: dir === 'lrTb' ? null : dir })
}

/** cell-level tcPr edits (direction / margins / noWrap / vAlign) on every selected cell */
export function setCellProps(patch: Record<string, unknown>): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    let tr = state.tr
    for (const [pos, cell] of selectedCells(state)) {
      tr = tr.setNodeMarkup(pos, undefined, { ...cell.attrs, ...patch, tcPrEdited: true })
    }
    dispatch?.(tr)
    return true
  }
}

/** trPr edits on the selected rows */
export function setRowProps(patch: Record<string, unknown>): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    let tr = state.tr
    rect.table.forEach((row, offset, index) => {
      if (index < rect.top || index >= rect.bottom) return
      tr = tr.setNodeMarkup(rect.tableStart + offset, undefined, { ...row.attrs, ...patch })
    })
    dispatch?.(tr)
    return true
  }
}

/** move the caret to the same column of another row / same row of another column (dialog prev/next) */
export function moveCaretInTable(dRow: number, dCol: number): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    const row = rect.top + dRow
    const col = rect.left + dCol
    if (row < 0 || row >= rect.map.height || col < 0 || col >= rect.map.width) return false
    const tr = state.tr
    caretIntoCell(tr, rect.tableStart - 1, rect.table, row, col)
    dispatch?.(tr)
    return true
  }
}

/** inside a table, or the whole table selected as a node (move handle / Select Table) */
export function inTableOrSelected(state: EditorState): boolean {
  const sel = state.selection
  return isInTable(state) || (sel instanceof NodeSelection && sel.node.type.name === 'docTable')
}

/** Word's Select Table for cell commands: the whole-table NodeSelection as a CellSelection over every cell */
export function tableCellsSelection(state: EditorState): CellSelection | null {
  const sel = state.selection
  if (!(sel instanceof NodeSelection) || sel.node.type.name !== 'docTable') return null
  const map = TableMap.get(sel.node)
  const start = sel.from + 1
  return CellSelection.create(state.doc, start + map.map[0], start + map.map[map.map.length - 1])
}

/** Forward Delete empties selected cells and preserves the table and cell formatting. */
export const clearTableCellContents: Command = (state, dispatch) => {
  const selection =
    state.selection instanceof CellSelection ? state.selection : tableCellsSelection(state)
  if (!selection) return false
  const tr = state.tr
  selection.forEachCell((cell, pos) => {
    if (cell.attrs.gridGap) return
    const first = cell.firstChild
    if (cell.childCount === 1 && first?.isTextblock && !first.content.size) return
    const empty = first?.isTextblock ? first.copy() : blankCellContent(state.schema, cell)
    tr.replaceWith(tr.mapping.map(pos + 1), tr.mapping.map(pos + cell.nodeSize - 1), empty)
  })
  if (tr.docChanged) dispatchStructural(dispatch, tr)
  return true
}

export function tabInTable(direction: 1 | -1): Command {
  return (state, dispatch) => {
    if (
      direction === 1 &&
      state.selection instanceof NodeSelection &&
      state.selection.node.type.name === 'docTable'
    ) {
      const tr = state.tr
      caretIntoCell(tr, state.selection.from, state.selection.node, 0, 0)
      dispatch?.(tr.scrollIntoView())
      return true
    }
    if (!isInTable(state)) return false
    const selection = state.selection
    const $cell =
      selection instanceof CellSelection
        ? direction === 1
          ? selection.$headCell.max(selection.$anchorCell)
          : selection.$headCell.min(selection.$anchorCell)
        : selectionCell(state)
    const table = $cell.node(-1)
    const tablePos = $cell.before(-1)
    const currentRow = $cell.index(-1)
    let rowPos = $cell.before()
    for (let r = currentRow; r >= 0 && r < table.childCount; r += direction) {
      const row = table.child(r)
      const from =
        r === currentRow ? $cell.index() + direction : direction === 1 ? 0 : row.childCount - 1
      let pos =
        r === currentRow
          ? direction === 1
            ? $cell.pos + $cell.nodeAfter!.nodeSize
            : $cell.pos
          : direction === 1
            ? rowPos + 1
            : rowPos + row.nodeSize - 1
      for (let c = from; c >= 0 && c < row.childCount; c += direction) {
        const cell = row.child(c)
        if (direction === -1) pos -= cell.nodeSize
        if (!cell.attrs.gridGap) {
          const start = state.doc.resolve(pos + 1)
          const end = state.doc.resolve(pos + cell.nodeSize - 1)
          const target = TextSelection.between(start, end)
          if (target.from >= start.pos && target.to <= end.pos) {
            dispatch?.(state.tr.setSelection(target).scrollIntoView())
            return true
          }
        }
        if (direction === 1) pos += cell.nodeSize
      }
      rowPos += direction === 1 ? row.nodeSize : -(table.maybeChild(r - 1)?.nodeSize ?? 0)
    }
    // Shift+Tab at the first cell keeps focus in the table. Tab at the last cell
    // appends a formatted row and moves into it in the same undoable edit.
    if (direction === -1) return true
    const tr = state.tr
    const row = table.childCount
    if (!insertFormattedRows(tr, tablePos, row, 1, row - 1)) return false
    caretIntoCell(tr, tablePos, tr.doc.nodeAt(tablePos)!, row, 0)
    dispatchStructural(dispatch, tr)
    return true
  }
}

/** ribbon table commands on a selected table act on all of its cells (Word) */
export function enterSelectedTable(
  state: EditorState,
  dispatch?: (tr: Transaction) => void,
): boolean {
  if (isInTable(state)) return true
  const cells = tableCellsSelection(state)
  if (!cells) return false
  dispatch?.(state.tr.setSelection(cells))
  return true
}

export type TableSelectKind = 'cell' | 'row' | 'column' | 'table'

/** Table ▸ Select: the caret's cell / row / column, or the whole table as a node */
export function selectTablePart(kind: TableSelectKind): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    if (kind === 'table') {
      dispatch?.(state.tr.setSelection(NodeSelection.create(state.doc, rect.tableStart - 1)))
      return true
    }
    const $cell = state.doc.resolve(
      rect.tableStart + rect.map.map[rect.top * rect.map.width + rect.left],
    )
    const current = state.selection instanceof CellSelection ? state.selection : null
    const $anchor = current?.$anchorCell ?? $cell
    const $head = current?.$headCell ?? $cell
    const selection =
      kind === 'row'
        ? CellSelection.rowSelection($anchor, $head)
        : kind === 'column'
          ? CellSelection.colSelection($anchor, $head)
          : new CellSelection($cell)
    dispatch?.(state.tr.setSelection(selection))
    return true
  }
}

/** table dialogs and menu commands change the document: refused with a hint on a read-only editor */
export function editableOrToast(editor: { isEditable: boolean }): boolean {
  if (editor.isEditable) return true
  showToast(t('ribbonReadOnlyEdit'), 'error')
  return false
}
