import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import { getActiveSubEditor } from '../editor/active-editor'
import type { InkTool } from '../editor/ink'

export interface Rect {
  left: number
  top: number
  right: number
  bottom: number
}

export interface Size {
  width: number
  height: number
}

export interface MiniToolbarTarget {
  editor: Editor
  key: string
}

export const MINI_TOOLBAR_GAP = 10
export const MINI_TOOLBAR_EDGE = 8

/** Resolve the active editable text editor if there is a non-empty text/range selection. */
export function resolveMiniToolbarTarget(
  mainEditor: Editor | null,
  opts: {
    hasDoc: boolean
    editable: boolean
    readMode: boolean
    inkTool: InkTool
    ctxMenuOpen?: boolean
  },
): MiniToolbarTarget | null {
  if (
    !opts.hasDoc ||
    !opts.editable ||
    opts.readMode ||
    opts.inkTool !== 'select' ||
    opts.ctxMenuOpen
  ) {
    return null
  }
  const sub = getActiveSubEditor()
  const editor = sub ?? mainEditor
  if (!editor || editor.isDestroyed || !editor.isEditable) return null
  const key = miniToolbarSelectionKey(mainEditor)
  return key === null ? null : { editor, key }
}

/** identity of the text selection in the active editor, null without one */
export function miniToolbarSelectionKey(mainEditor: Editor | null): string | null {
  const sub = getActiveSubEditor()
  const editor = sub ?? mainEditor
  if (!editor || editor.isDestroyed) return null
  const sel = editor.state.selection
  if (sel.empty || sel instanceof NodeSelection) return null
  return `${sub ? 's' : 'm'}:${sel.from}:${sel.to}`
}

function unionRects(rects: ReadonlyArray<Rect>): Rect | null {
  let left = Infinity
  let top = Infinity
  let right = -Infinity
  let bottom = -Infinity
  for (const r of rects) {
    if (!Number.isFinite(r.left) || !Number.isFinite(r.top)) continue
    if (!Number.isFinite(r.right) || !Number.isFinite(r.bottom)) continue
    if (r.right < r.left || r.bottom < r.top) continue
    left = Math.min(left, r.left)
    top = Math.min(top, r.top)
    right = Math.max(right, r.right)
    bottom = Math.max(bottom, r.bottom)
  }
  return left <= right && top <= bottom ? { left, top, right, bottom } : null
}

function measurePosRect(editor: Editor, pos: number): Rect | null {
  try {
    const c = editor.view.coordsAtPos(pos)
    if (!Number.isFinite(c.left) || !Number.isFinite(c.top)) return null
    return { left: c.left, top: c.top, right: c.right, bottom: c.bottom }
  } catch {
    return null
  }
}

function measureDomRangeRect(editor: Editor, from: number, to: number): Rect | null {
  if (typeof document === 'undefined' || from >= to) return null
  try {
    const start = editor.view.domAtPos(from)
    const end = editor.view.domAtPos(to)
    const range = document.createRange()
    range.setStart(start.node, start.offset)
    range.setEnd(end.node, end.offset)
    const clientRects = Array.from(range.getClientRects()).filter(
      (r) => r.width > 0 || r.height > 0,
    )
    if (clientRects.length > 0) {
      return unionRects(
        clientRects.map((r) => ({
          left: r.left,
          top: r.top,
          right: r.right,
          bottom: r.bottom,
        })),
      )
    }
    const bounding = range.getBoundingClientRect()
    if (bounding.width > 0 || bounding.height > 0) {
      return {
        left: bounding.left,
        top: bounding.top,
        right: bounding.right,
        bottom: bounding.bottom,
      }
    }
    return null
  } catch {
    return null
  }
}

function measureRangeRect(editor: Editor, from: number, to: number): Rect | null {
  const domRect = measureDomRangeRect(editor, from, to)
  if (domRect) return domRect
  const startRect = measurePosRect(editor, from)
  const endRect = measurePosRect(editor, to)
  const parts = [startRect, endRect].filter((r): r is Rect => r !== null)
  return unionRects(parts)
}

/** Measure viewport bounding rect of the current selection and optional head caret rect. */
export function measureSelectionGeometry(editor: Editor): {
  selectionRect: Rect
  headRect: Rect | null
} | null {
  const sel = editor.state.selection
  if (sel.empty || sel instanceof NodeSelection) return null
  const selectionRect = (() => {
    if (sel instanceof CellSelection) {
      const cellRects: Rect[] = []
      sel.forEachCell((_node, pos) => {
        const dom = editor.view.nodeDOM(pos)
        if (dom instanceof HTMLElement) {
          const r = dom.getBoundingClientRect()
          if (r.width > 0 || r.height > 0) {
            cellRects.push({ left: r.left, top: r.top, right: r.right, bottom: r.bottom })
          }
        }
      })
      return (
        unionRects(cellRects) ??
        unionRects(
          sel.ranges
            .map((r) => measureRangeRect(editor, r.$from.pos, r.$to.pos))
            .filter((r): r is Rect => r !== null),
        )
      )
    }
    return measureRangeRect(editor, sel.from, sel.to)
  })()
  if (!selectionRect) return null
  return {
    selectionRect,
    headRect: measurePosRect(editor, sel.head),
  }
}

/** Visible viewport rectangle for the editor scroll area so floating chrome never overlaps ribbon/ruler. */
export function getVisibleEditorBounds(
  scroller: Element | null,
  viewportWidth: number,
  viewportHeight: number,
): Rect {
  const winRect: Rect = { left: 0, top: 0, right: viewportWidth, bottom: viewportHeight }
  if (!scroller) return winRect
  const sr = scroller.getBoundingClientRect()
  if (sr.width <= 0 || sr.height <= 0) return winRect
  const left = Math.max(winRect.left, sr.left)
  const top = Math.max(winRect.top, sr.top)
  const right = Math.min(winRect.right, sr.right)
  const bottom = Math.min(winRect.bottom, sr.bottom)
  return left < right && top < bottom ? { left, top, right, bottom } : winRect
}

function overlapsVertically(top: number, height: number, rect: Rect): boolean {
  return top < rect.bottom && top + height > rect.top
}

/**
 * Compute viewport coordinates for the Mini Toolbar near `selectionRect`.
 * Returns `null` when the selection has scrolled completely outside `bounds`.
 */
export function computeMiniToolbarPosition({
  selectionRect,
  headRect = null,
  toolbarSize,
  bounds,
  gap = MINI_TOOLBAR_GAP,
  edge = MINI_TOOLBAR_EDGE,
}: {
  selectionRect: Rect
  headRect?: Rect | null
  toolbarSize: Size
  bounds: Rect
  gap?: number
  edge?: number
}): { left: number; top: number } | null {
  if (
    selectionRect.bottom <= bounds.top ||
    selectionRect.top >= bounds.bottom ||
    selectionRect.right <= bounds.left ||
    selectionRect.left >= bounds.right
  ) {
    return null
  }

  const width = Math.max(1, toolbarSize.width)
  const height = Math.max(1, toolbarSize.height)
  const minLeft = bounds.left + edge
  const maxLeft = Math.max(minLeft, bounds.right - width - edge)
  const visibleLeft = Math.max(selectionRect.left, bounds.left)
  const visibleRight = Math.min(selectionRect.right, bounds.right)
  const centerX = (visibleLeft + visibleRight) / 2 - width / 2
  const left = Math.round(Math.min(maxLeft, Math.max(minLeft, centerX)))

  const minTop = bounds.top + edge
  const maxTop = Math.max(minTop, bounds.bottom - height - edge)
  const aboveTop = selectionRect.top - gap - height
  const belowTop = selectionRect.bottom + gap

  let top: number | null = null
  if (
    aboveTop >= minTop &&
    aboveTop <= maxTop &&
    !overlapsVertically(aboveTop, height, selectionRect)
  ) {
    top = aboveTop
  } else if (
    belowTop >= minTop &&
    belowTop <= maxTop &&
    !overlapsVertically(belowTop, height, selectionRect)
  ) {
    top = belowTop
  } else if (headRect && headRect.bottom > bounds.top && headRect.top < bounds.bottom) {
    const headAbove = headRect.top - gap - height
    const headBelow = headRect.bottom + gap
    if (
      headAbove >= minTop &&
      headAbove <= maxTop &&
      !overlapsVertically(headAbove, height, headRect)
    ) {
      top = headAbove
    } else if (
      headBelow >= minTop &&
      headBelow <= maxTop &&
      !overlapsVertically(headBelow, height, headRect)
    ) {
      top = headBelow
    }
  }

  if (top === null) {
    const preferredTop =
      selectionRect.top >= minTop ? Math.max(minTop, selectionRect.top - gap - height) : minTop
    top = Math.min(maxTop, Math.max(minTop, preferredTop))
  }

  return { left, top: Math.round(top) }
}
