import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { CellSelection, TableMap, columnResizingPluginKey } from '@tiptap/pm/tables'
import { measuredDomColumnWidths } from './table-column-drag'
import { insertColumnAtBoundary, insertRowAtBoundary } from './table-ops'

/** Transaction meta permitting explicit single-cell or handle-driven CellSelection. */
export const ALLOW_CELL_SELECTION_META = 'allowCellSelection'

const tableSelectionHandlesKey = new PluginKey('tableSelectionHandles')

const suppressNextClickViews = new WeakSet<EditorView>()

/** Floating chrome & interactive controls that must never be hijacked by table handles. */
const FLOATING_UI_SELECTOR =
  '.ctx-menu, .ctx-submenu, .modal, .modal-backdrop, .layout-menu, .gcp-palette, .paste-options-chip, .doc-table-handle, .doc-table-resize, .doc-table-add-row-btn, .doc-table-add-col-btn, [role="menu"], [role="dialog"], button'

/** Mark that mousedown handled a table selection and the matching click must not collapse it. */
export function markSuppressNextTableCellClick(view: EditorView): void {
  suppressNextClickViews.add(view)
}

/** Consume the one-shot click suppression flag set by table handle mousedown. */
export function consumeSuppressTableCellClick(view: EditorView): boolean {
  if (!suppressNextClickViews.has(view)) return false
  suppressNextClickViews.delete(view)
  return true
}

export type TableSelectZone = 'cell' | 'row' | 'col'

interface TableContext {
  tablePos: number
  tableEl: HTMLTableElement
  tableNode: PmNode
  map: TableMap
  rect: DOMRect
  scale: number
}

interface RowEntry {
  rowIdx: number
  tr: HTMLTableRowElement
  rect: DOMRect
}

function isFloatingOverlayTarget(view: EditorView, target: EventTarget | null): boolean {
  if (!(target instanceof Element)) return true
  if (target.closest(FLOATING_UI_SELECTOR)) return true
  const host = view.dom.parentElement ?? view.dom
  return !host.contains(target)
}

function resolveTablePos(view: EditorView, tableEl: HTMLTableElement): number | null {
  let found: number | null = null
  view.state.doc.descendants((node, pos) => {
    if (found !== null) return false
    if (node.type.name === 'docTable' && view.nodeDOM(pos) === tableEl) {
      found = pos
      return false
    }
    return true
  })
  return found
}

function findNearTable(view: EditorView, clientX: number, clientY: number): TableContext | null {
  const tables = Array.from(view.dom.querySelectorAll('table.doc-table'))
  for (const el of tables) {
    if (!(el instanceof HTMLTableElement)) continue
    const rect = el.getBoundingClientRect()
    if (rect.width <= 0 || rect.height <= 0) continue
    if (
      clientX < rect.left - 26 ||
      clientX > rect.right + 8 ||
      clientY < rect.top - 18 ||
      clientY > rect.bottom + 8
    ) {
      continue
    }
    const tablePos = resolveTablePos(view, el)
    if (tablePos === null) continue
    const tableNode = view.state.doc.nodeAt(tablePos)
    if (!tableNode || tableNode.type.name !== 'docTable') continue
    const scale = el.offsetWidth > 0 ? rect.width / el.offsetWidth : 1
    return {
      tablePos,
      tableEl: el,
      tableNode,
      map: TableMap.get(tableNode),
      rect,
      scale,
    }
  }
  return null
}

function realRowEntries(view: EditorView, ctx: TableContext): RowEntry[] {
  const out: RowEntry[] = []
  let rowIdx = 0
  ctx.tableNode.forEach((child, offset) => {
    if (child.type.name !== 'docTableRow') return
    const tr = view.nodeDOM(ctx.tablePos + 1 + offset)
    if (tr instanceof HTMLTableRowElement && tr.offsetHeight > 0) {
      out.push({ rowIdx, tr, rect: tr.getBoundingClientRect() })
    }
    rowIdx += 1
  })
  return out
}

function columnIntervals(
  ctx: TableContext,
): Array<{ colIdx: number; left: number; right: number }> {
  const widths = measuredDomColumnWidths(ctx.tableEl, ctx.map.width)
  const intervals: Array<{ colIdx: number; left: number; right: number }> = []
  if (!widths || widths.length !== ctx.map.width) {
    const colW = ctx.rect.width / Math.max(1, ctx.map.width)
    for (let c = 0; c < ctx.map.width; c++) {
      intervals.push({
        colIdx: c,
        left: ctx.rect.left + c * colW,
        right: ctx.rect.left + (c + 1) * colW,
      })
    }
    return intervals
  }
  let x = ctx.rect.left
  for (let c = 0; c < widths.length; c++) {
    const wPx = widths[c] * ctx.scale
    intervals.push({ colIdx: c, left: x, right: x + wPx })
    x += wPx
  }
  return intervals
}

function resolveMaxWidthPx(view: EditorView, tableEl: HTMLTableElement): number {
  const docW = getComputedStyle(tableEl).getPropertyValue('--doc-content-w').trim()
  const parsedDocW = docW.endsWith('px') ? Number.parseFloat(docW) : Number.NaN
  if (Number.isFinite(parsedDocW) && parsedDocW > 0) return parsedDocW
  const sectW = Number.parseFloat(
    getComputedStyle(view.dom).getPropertyValue('--section-content-w'),
  )
  if (Number.isFinite(sectW) && sectW > 0) return sectW
  return 624
}

function cellPosInNode(
  ctx: TableContext,
  rowIdx: number,
  colIdx: number,
): { pos: number; node: PmNode } | null {
  const { map, tablePos, tableNode } = ctx
  if (rowIdx < 0 || rowIdx >= map.height || colIdx < 0 || colIdx >= map.width) return null
  const rel = map.map[rowIdx * map.width + colIdx]
  if (rel === undefined) return null
  const node = tableNode.nodeAt(rel)
  if (!node || node.attrs.gridGap) return null
  return { pos: tablePos + 1 + rel, node }
}

function selectRowRange(view: EditorView, ctx: TableContext, r1: number, r2: number): boolean {
  const minR = Math.max(0, Math.min(r1, r2))
  const maxR = Math.min(ctx.map.height - 1, Math.max(r1, r2))
  let firstPos: number | null = null
  let lastPos: number | null = null
  for (let r = minR; r <= maxR; r++) {
    for (let c = 0; c < ctx.map.width; c++) {
      const hit = cellPosInNode(ctx, r, c)
      if (!hit) continue
      if (firstPos === null) firstPos = hit.pos
      lastPos = hit.pos
    }
  }
  if (firstPos === null || lastPos === null) return false
  const $anchor = view.state.doc.resolve(firstPos)
  const $head = view.state.doc.resolve(lastPos)
  const sel = CellSelection.create(view.state.doc, $anchor.pos, $head.pos)
  view.dispatch(view.state.tr.setSelection(sel).setMeta(ALLOW_CELL_SELECTION_META, true))
  return true
}

function selectColumnRange(view: EditorView, ctx: TableContext, c1: number, c2: number): boolean {
  const minC = Math.max(0, Math.min(c1, c2))
  const maxC = Math.min(ctx.map.width - 1, Math.max(c1, c2))
  let firstPos: number | null = null
  let lastPos: number | null = null
  for (let r = 0; r < ctx.map.height; r++) {
    for (let c = minC; c <= maxC; c++) {
      const hit = cellPosInNode(ctx, r, c)
      if (!hit) continue
      if (firstPos === null) firstPos = hit.pos
      lastPos = hit.pos
    }
  }
  if (firstPos === null || lastPos === null) return false
  const sel = CellSelection.create(view.state.doc, firstPos, lastPos)
  view.dispatch(view.state.tr.setSelection(sel).setMeta(ALLOW_CELL_SELECTION_META, true))
  return true
}

function cellFromPoint(
  view: EditorView,
  target: EventTarget | null,
  clientX: number,
  clientY: number,
): {
  cellEl: HTMLTableCellElement
  cellPos: number
  rect: DOMRect
} | null {
  const el =
    target instanceof Element
      ? target
      : typeof document !== 'undefined'
        ? document.elementFromPoint(clientX, clientY)
        : null
  const td = el?.closest('td, th')
  if (!(td instanceof HTMLTableCellElement) || !view.dom.contains(td)) return null
  if (td.hasAttribute('data-grid-gap')) return null
  try {
    const rawPos = view.posAtDOM(td, 0)
    const $pos = view.state.doc.resolve(rawPos)
    for (let d = $pos.depth; d > 0; d--) {
      const role = $pos.node(d).type.spec.tableRole
      if (role === 'cell' || role === 'header_cell') {
        return { cellEl: td, cellPos: $pos.before(d), rect: td.getBoundingClientRect() }
      }
    }
  } catch {
    return null
  }
  return null
}

function resolveAddSeam(
  view: EditorView,
  ctx: TableContext,
  clientX: number,
  clientY: number,
):
  | { kind: 'row'; ctx: TableContext; atIndex: number; seamY: number }
  | { kind: 'col'; ctx: TableContext; atIndex: number; seamX: number }
  | null {
  if (clientX >= ctx.rect.left - 24 && clientX <= ctx.rect.left + 20) {
    const rows = realRowEntries(view, ctx)
    if (rows.length > 0) {
      const seams: Array<{ atIndex: number; y: number }> = []
      if (clientX >= ctx.rect.left + 4) {
        seams.push({ atIndex: 0, y: rows[0].rect.top })
      }
      for (const r of rows) {
        seams.push({ atIndex: r.rowIdx + 1, y: r.rect.bottom })
      }
      let best: { atIndex: number; y: number; dist: number } | null = null
      for (const s of seams) {
        const dist = Math.abs(clientY - s.y)
        if (dist <= 6 && (!best || dist < best.dist)) best = { ...s, dist }
      }
      if (best) return { kind: 'row', ctx, atIndex: best.atIndex, seamY: best.y }
    }
  }

  if (clientY >= ctx.rect.top - 18 && clientY <= ctx.rect.top + 14) {
    const cols = columnIntervals(ctx)
    if (cols.length > 0) {
      const seams: Array<{ atIndex: number; x: number }> = []
      if (clientY >= ctx.rect.top + 2) {
        seams.push({ atIndex: 0, x: cols[0].left })
      }
      for (const c of cols) {
        seams.push({ atIndex: c.colIdx + 1, x: c.right })
      }
      let best: { atIndex: number; x: number; dist: number } | null = null
      for (const s of seams) {
        const dist = Math.abs(clientX - s.x)
        if (dist <= 6 && (!best || dist < best.dist)) best = { ...s, dist }
      }
      if (best) return { kind: 'col', ctx, atIndex: best.atIndex, seamX: best.x }
    }
  }

  return null
}

function resolveHitZone(
  view: EditorView,
  event: MouseEvent,
): {
  zone: TableSelectZone
  ctx: TableContext
  rowIdx?: number
  colIdx?: number
  cellPos?: number
} | null {
  const target = event.target
  if (isFloatingOverlayTarget(view, target)) return null

  const resize = columnResizingPluginKey.getState(view.state) as
    { activeHandle?: number } | undefined
  if ((resize?.activeHandle ?? -1) !== -1) return null

  const docPage = view.dom.closest('.doc-page')
  if (docPage?.classList.contains('row-resize-cursor')) return null

  const ctx = findNearTable(view, event.clientX, event.clientY)
  if (!ctx) return null

  // 1. Row left margin: outer left band [tableRect.left - 24, tableRect.left - 1]
  if (event.clientX >= ctx.rect.left - 24 && event.clientX < ctx.rect.left) {
    const rows = realRowEntries(view, ctx)
    const hitRow = rows.find((r) => event.clientY >= r.rect.top && event.clientY <= r.rect.bottom)
    if (hitRow) {
      return { zone: 'row', ctx, rowIdx: hitRow.rowIdx }
    }
  }

  // 2. Column top edge: band [tableRect.top - 14, tableRect.top + 5]
  if (
    event.clientY >= ctx.rect.top - 14 &&
    event.clientY <= ctx.rect.top + 5 &&
    event.clientX >= ctx.rect.left + 2 &&
    event.clientX <= ctx.rect.right
  ) {
    const cols = columnIntervals(ctx)
    const hitCol = cols.find((c) => event.clientX >= c.left && event.clientX <= c.right - 3)
    if (hitCol) {
      return { zone: 'col', ctx, colIdx: hitCol.colIdx }
    }
  }

  // 3. Single cell inner-left edge: first ~5px inside a cell (before cell text padding)
  const cellHit = cellFromPoint(view, target, event.clientX, event.clientY)
  if (cellHit) {
    const padL = Number.parseFloat(getComputedStyle(cellHit.cellEl).paddingLeft) || 6
    const maxEdge = Math.min(5, Math.max(3, padL - 1))
    if (event.clientX >= cellHit.rect.left + 1 && event.clientX <= cellHit.rect.left + maxEdge) {
      return { zone: 'cell', ctx, cellPos: cellHit.cellPos }
    }
  }

  return null
}

function makeAddButton(cls: string, label: string): HTMLButtonElement {
  const btn = document.createElement('button')
  btn.type = 'button'
  btn.className = cls
  btn.textContent = '+'
  btn.title = label
  btn.setAttribute('aria-label', label)
  btn.setAttribute('contenteditable', 'false')
  btn.style.display = 'none'
  return btn
}

function makeGuide(cls: string): HTMLDivElement {
  const el = document.createElement('div')
  el.className = cls
  el.setAttribute('contenteditable', 'false')
  el.style.display = 'none'
  return el
}

/**
 * Word-style table mouse selection handles + border hover "+" insert controls:
 * - Inner-left cell edge click selects that single cell
 * - Left margin hover/click/vertical-drag selects rows
 * - Top edge hover/click/horizontal-drag selects columns
 * - Horizontal/vertical seam hover shows Word-style "+" buttons to insert rows/columns
 */
export function tableSelectionHandlesPlugin(): Plugin {
  return new Plugin({
    key: tableSelectionHandlesKey,
    view(editorView) {
      let activeDrag: {
        kind: 'row' | 'col'
        ctx: TableContext
        anchorIdx: number
        onMove: (ev: MouseEvent) => void
        onUp: () => void
        root: Document
      } | null = null

      const addRowBtn = makeAddButton('doc-table-add-row-btn', 'Insert Row')
      const addColBtn = makeAddButton('doc-table-add-col-btn', 'Insert Column')
      const addRowGuide = makeGuide('doc-table-add-guide-row')
      const addColGuide = makeGuide('doc-table-add-guide-col')

      let pendingRow: { tablePos: number; atIndex: number } | null = null
      let pendingCol: { tablePos: number; atIndex: number; maxWidthPx: number } | null = null
      let hideTimer: ReturnType<typeof setTimeout> | null = null

      const host = (): HTMLElement | null => {
        const parent = editorView.dom.parentElement
        if (!parent) return null
        parent.style.position ||= 'relative'
        if (addRowGuide.parentElement !== parent) {
          parent.append(addRowGuide, addColGuide, addRowBtn, addColBtn)
        }
        return parent
      }

      const hideAddControls = () => {
        if (hideTimer !== null) {
          clearTimeout(hideTimer)
          hideTimer = null
        }
        addRowBtn.style.display = 'none'
        addColBtn.style.display = 'none'
        addRowGuide.style.display = 'none'
        addColGuide.style.display = 'none'
        pendingRow = null
        pendingCol = null
      }

      const scheduleHideAddControls = () => {
        if (hideTimer !== null) return
        hideTimer = setTimeout(() => {
          hideTimer = null
          hideAddControls()
        }, 150)
      }

      const cancelHideAddControls = () => {
        if (hideTimer !== null) {
          clearTimeout(hideTimer)
          hideTimer = null
        }
      }

      const showRowAdd = (ctx: TableContext, atIndex: number, seamY: number) => {
        const container = host()
        if (!container) return
        cancelHideAddControls()
        const containerRect = container.getBoundingClientRect()
        const scale = container.offsetWidth ? containerRect.width / container.offsetWidth : 1
        const tableLeft = (ctx.rect.left - containerRect.left) / scale
        const top = (seamY - containerRect.top) / scale + container.scrollTop
        addColBtn.style.display = 'none'
        addColGuide.style.display = 'none'
        pendingCol = null
        pendingRow = { tablePos: ctx.tablePos, atIndex }
        addRowGuide.style.display = 'block'
        addRowGuide.style.left = `${tableLeft}px`
        addRowGuide.style.top = `${top}px`
        addRowGuide.style.width = `${ctx.rect.width / scale}px`
        addRowBtn.style.display = 'flex'
        addRowBtn.style.left = `${tableLeft - 14}px`
        addRowBtn.style.top = `${top - 8}px`
      }

      const showColAdd = (ctx: TableContext, atIndex: number, seamX: number) => {
        const container = host()
        if (!container) return
        cancelHideAddControls()
        const containerRect = container.getBoundingClientRect()
        const scale = container.offsetWidth ? containerRect.width / container.offsetWidth : 1
        const tableTop = (ctx.rect.top - containerRect.top) / scale + container.scrollTop
        const left = (seamX - containerRect.left) / scale
        addRowBtn.style.display = 'none'
        addRowGuide.style.display = 'none'
        pendingRow = null
        pendingCol = {
          tablePos: ctx.tablePos,
          atIndex,
          maxWidthPx: resolveMaxWidthPx(editorView, ctx.tableEl),
        }
        addColGuide.style.display = 'block'
        addColGuide.style.left = `${left}px`
        addColGuide.style.top = `${tableTop}px`
        addColGuide.style.height = `${ctx.rect.height / scale}px`
        addColBtn.style.display = 'flex'
        addColBtn.style.left = `${left - 8}px`
        addColBtn.style.top = `${tableTop - 14}px`
      }

      const onBtnHoverEnter = () => cancelHideAddControls()
      const onBtnHoverLeave = () => scheduleHideAddControls()

      const preventDown = (ev: MouseEvent) => {
        ev.preventDefault()
        ev.stopPropagation()
      }

      const onAddRowClick = (ev: MouseEvent) => {
        ev.preventDefault()
        ev.stopPropagation()
        if (!editorView.editable || !pendingRow) return
        const { tablePos, atIndex } = pendingRow
        hideAddControls()
        editorView.focus()
        insertRowAtBoundary(tablePos, atIndex)(editorView.state, editorView.dispatch)
      }

      const onAddColClick = (ev: MouseEvent) => {
        ev.preventDefault()
        ev.stopPropagation()
        if (!editorView.editable || !pendingCol) return
        const { tablePos, atIndex, maxWidthPx } = pendingCol
        hideAddControls()
        editorView.focus()
        insertColumnAtBoundary(tablePos, atIndex, maxWidthPx)(editorView.state, editorView.dispatch)
      }

      addRowBtn.addEventListener('mouseenter', onBtnHoverEnter)
      addRowBtn.addEventListener('mouseleave', onBtnHoverLeave)
      addRowBtn.addEventListener('mousedown', preventDown)
      addRowBtn.addEventListener('click', onAddRowClick)

      addColBtn.addEventListener('mouseenter', onBtnHoverEnter)
      addColBtn.addEventListener('mouseleave', onBtnHoverLeave)
      addColBtn.addEventListener('mousedown', preventDown)
      addColBtn.addEventListener('click', onAddColClick)

      const setZoneAttr = (zone: TableSelectZone | null) => {
        const pageEl = editorView.dom.closest('.doc-page')
        if (!pageEl) return
        if (zone) pageEl.setAttribute('data-table-select-zone', zone)
        else pageEl.removeAttribute('data-table-select-zone')
      }

      const stopDrag = () => {
        if (!activeDrag) return
        activeDrag.root.removeEventListener('mousemove', activeDrag.onMove, true)
        activeDrag.root.removeEventListener('mouseup', activeDrag.onUp, true)
        activeDrag = null
      }

      const onMouseMove = (ev: MouseEvent) => {
        if (activeDrag || !editorView.editable) return
        const target = ev.target
        if (
          target instanceof Element &&
          target.closest('.doc-table-add-row-btn, .doc-table-add-col-btn')
        ) {
          cancelHideAddControls()
          setZoneAttr(null)
          return
        }
        if (isFloatingOverlayTarget(editorView, target)) {
          setZoneAttr(null)
          scheduleHideAddControls()
          return
        }

        const near = findNearTable(editorView, ev.clientX, ev.clientY)
        const seam = near ? resolveAddSeam(editorView, near, ev.clientX, ev.clientY) : null
        if (seam?.kind === 'row') {
          showRowAdd(seam.ctx, seam.atIndex, seam.seamY)
        } else if (seam?.kind === 'col') {
          showColAdd(seam.ctx, seam.atIndex, seam.seamX)
        } else {
          scheduleHideAddControls()
        }

        const hit = resolveHitZone(editorView, ev)
        setZoneAttr(hit ? hit.zone : null)
      }

      const onMouseDown = (ev: MouseEvent) => {
        if (!editorView.editable) return
        if (ev.button !== 0 || ev.shiftKey || ev.metaKey || ev.ctrlKey) return
        const hit = resolveHitZone(editorView, ev)
        if (!hit) return

        ev.preventDefault()
        ev.stopPropagation()
        markSuppressNextTableCellClick(editorView)
        hideAddControls()

        if (hit.zone === 'cell' && hit.cellPos !== undefined) {
          const sel = CellSelection.create(editorView.state.doc, hit.cellPos, hit.cellPos)
          editorView.dispatch(
            editorView.state.tr.setSelection(sel).setMeta(ALLOW_CELL_SELECTION_META, true),
          )
          editorView.focus()
          return
        }

        if (hit.zone === 'row' && hit.rowIdx !== undefined) {
          const anchorRow = hit.rowIdx
          const ctx = hit.ctx
          selectRowRange(editorView, ctx, anchorRow, anchorRow)
          editorView.focus()
          stopDrag()
          const root = editorView.dom.ownerDocument ?? document
          const onMove = (moveEv: MouseEvent) => {
            if (!(moveEv.buttons & 1)) return stopDrag()
            const rows = realRowEntries(editorView, ctx)
            if (rows.length === 0) return
            let targetRow = anchorRow
            if (moveEv.clientY <= rows[0].rect.top) {
              targetRow = rows[0].rowIdx
            } else if (moveEv.clientY >= rows[rows.length - 1].rect.bottom) {
              targetRow = rows[rows.length - 1].rowIdx
            } else {
              const found = rows.find(
                (r) => moveEv.clientY >= r.rect.top && moveEv.clientY <= r.rect.bottom,
              )
              if (found) targetRow = found.rowIdx
            }
            selectRowRange(editorView, ctx, anchorRow, targetRow)
          }
          const onUp = () => stopDrag()
          activeDrag = { kind: 'row', ctx, anchorIdx: anchorRow, onMove, onUp, root }
          root.addEventListener('mousemove', onMove, true)
          root.addEventListener('mouseup', onUp, true)
          return
        }

        if (hit.zone === 'col' && hit.colIdx !== undefined) {
          const anchorCol = hit.colIdx
          const ctx = hit.ctx
          selectColumnRange(editorView, ctx, anchorCol, anchorCol)
          editorView.focus()
          stopDrag()
          const root = editorView.dom.ownerDocument ?? document
          const onMove = (moveEv: MouseEvent) => {
            if (!(moveEv.buttons & 1)) return stopDrag()
            const cols = columnIntervals(ctx)
            if (cols.length === 0) return
            let targetCol = anchorCol
            if (moveEv.clientX <= cols[0].left) {
              targetCol = cols[0].colIdx
            } else if (moveEv.clientX >= cols[cols.length - 1].right) {
              targetCol = cols[cols.length - 1].colIdx
            } else {
              const found = cols.find((c) => moveEv.clientX >= c.left && moveEv.clientX <= c.right)
              if (found) targetCol = found.colIdx
            }
            selectColumnRange(editorView, ctx, anchorCol, targetCol)
          }
          const onUp = () => stopDrag()
          activeDrag = { kind: 'col', ctx, anchorIdx: anchorCol, onMove, onUp, root }
          root.addEventListener('mousemove', onMove, true)
          root.addEventListener('mouseup', onUp, true)
        }
      }

      const root = editorView.dom.ownerDocument ?? document
      // Listen on document capture so outer margin hits slightly outside view.dom still fire reliably
      root.addEventListener('mousemove', onMouseMove, true)
      root.addEventListener('mousedown', onMouseDown, true)

      return {
        destroy() {
          stopDrag()
          hideAddControls()
          setZoneAttr(null)
          addRowBtn.removeEventListener('mouseenter', onBtnHoverEnter)
          addRowBtn.removeEventListener('mouseleave', onBtnHoverLeave)
          addRowBtn.removeEventListener('mousedown', preventDown)
          addRowBtn.removeEventListener('click', onAddRowClick)
          addColBtn.removeEventListener('mouseenter', onBtnHoverEnter)
          addColBtn.removeEventListener('mouseleave', onBtnHoverLeave)
          addColBtn.removeEventListener('mousedown', preventDown)
          addColBtn.removeEventListener('click', onAddColClick)
          addRowBtn.remove()
          addColBtn.remove()
          addRowGuide.remove()
          addColGuide.remove()
          root.removeEventListener('mousemove', onMouseMove, true)
          root.removeEventListener('mousedown', onMouseDown, true)
        },
      }
    },
  })
}
