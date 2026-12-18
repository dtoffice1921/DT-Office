import { describe, expect, it } from 'vitest'
import type { EditorView } from '@tiptap/pm/view'
import { holdScroll } from '../src/renderer/editor/hold-scroll'

/** a 700px viewport at screen y 100 over a long document; `docY` is the caret's flow position */
function setup(scrollTop: number, docY: number, focused = true) {
  const scroller = document.createElement('div')
  scroller.getBoundingClientRect = () => ({ top: 100, bottom: 800 }) as DOMRect
  scroller.scrollTop = scrollTop
  const caret = { docY }
  const view = {
    hasFocus: () => focused,
    state: { selection: { head: 1 } },
    coordsAtPos: () => {
      const top = 100 + caret.docY - scroller.scrollTop
      return { top, bottom: top + 20 }
    },
  } as unknown as EditorView
  return { scroller, view, caret }
}

describe('holdScroll', () => {
  it('undoes the jump a pass causes when it moves nothing', () => {
    const { scroller, view } = setup(18253, 18553)
    const restore = holdScroll(scroller, view)
    scroller.scrollTop = 26067 // scroll anchoring while the page gaps were hidden
    restore()
    expect(scroller.scrollTop).toBe(18253)
  })

  it('follows a caret whose line moved to another page, at the same screen height', () => {
    const { scroller, view, caret } = setup(18150, 18450)
    const restore = holdScroll(scroller, view)
    caret.docY = 17700 // the page break above it went
    scroller.scrollTop = 25964
    restore()
    expect(scroller.scrollTop).toBe(17400)
    expect(view.coordsAtPos(1).top).toBe(400)
  })

  it('follows a line left cut by the viewport edge', () => {
    const { scroller, view, caret } = setup(1000, 1300)
    const restore = holdScroll(scroller, view)
    caret.docY = 1690 // 10px of its 20 are below the fold
    restore()
    expect(scroller.scrollTop).toBe(1390)
  })

  it('stays put while the caret is still on screen', () => {
    const { scroller, view, caret } = setup(1000, 1300)
    const restore = holdScroll(scroller, view)
    caret.docY = 1500
    restore()
    expect(scroller.scrollTop).toBe(1000)
  })

  it('never pulls back a reader who scrolled away from the caret, or left the editor', () => {
    for (const s of [setup(9000, 300), setup(1000, 1300, false)]) {
      const at = s.scroller.scrollTop
      const restore = holdScroll(s.scroller, s.view)
      s.caret.docY = 5000
      restore()
      expect(s.scroller.scrollTop).toBe(at)
    }
  })
})
