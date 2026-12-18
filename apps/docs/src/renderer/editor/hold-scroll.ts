import type { EditorView } from '@tiptap/pm/view'

/** caret box in viewport px, or null when it has none (unmapped DOM) */
function caretBox(view: EditorView): { top: number; bottom: number } | null {
  try {
    return view.coordsAtPos(view.state.selection.head)
  } catch {
    return null
  }
}

/**
 * Keeps the reader's place across a pagination pass; call the result once the
 * pass is done.
 *
 * A pass hides every page gap while it measures, so the content above the
 * viewport shrinks by thousands of px and grows back. Chromium's scroll
 * anchoring answers both steps, but not always both alike: with a page turn at
 * the viewport's top it could skip the first and answer the second, and the view
 * ended up many pages below the edit. The scroll offset is therefore put back.
 *
 * The edit itself can still move the caret's line to another page (a page break
 * removed above it, a line pushed over a page end). A focused caret that was on
 * screen before the pass and is not after it stays at the same screen height:
 * the view follows it, as in Word.
 */
export function holdScroll(scroller: Element, view: EditorView | null): () => void {
  const { scrollTop, scrollLeft } = scroller
  const onScreen = (c: { top: number; bottom: number }) => {
    const r = scroller.getBoundingClientRect()
    return c.bottom > r.top && c.top < r.bottom
  }
  const wholly = (c: { top: number; bottom: number }) => {
    const r = scroller.getBoundingClientRect()
    return c.top >= r.top && c.bottom <= r.bottom
  }
  const before = view?.hasFocus() ? caretBox(view) : null
  const follow = before !== null && onScreen(before)
  return () => {
    // a write also drops the browser's pending scroll-anchor adjustment
    scroller.scrollTop = scrollTop
    scroller.scrollLeft = scrollLeft
    if (!follow || !view) return
    const after = caretBox(view)
    // a line cut by the viewport's edge counts as gone, unless it already was
    const there = after && (wholly(before) ? wholly(after) : onScreen(after))
    if (after && !there) scroller.scrollTop = scrollTop + after.top - before.top
  }
}
