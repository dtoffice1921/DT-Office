/**
 * Floating shape stacking: the relativeHeight rank orders overlapping floats
 * within the same z bands the image renderer uses (behind < -1 < text < 1 <=
 * front), so a full-page background shape stays under later-ranked text boxes.
 */
import { describe, expect, it } from 'vitest'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { DOMSerializer } from '@tiptap/pm/model'
import { renderTextboxSpec, textboxBoxStyle } from '../src/renderer/editor/protected-render'
import { findBehindBoxAt } from '../src/renderer/editor/extensions'

const box = (extra: Partial<TextboxDisplay>): TextboxDisplay => ({
  paras: [],
  fill: '00FF00',
  floating: true,
  ...extra,
})

describe('textboxBoxStyle border', () => {
  it('a stroked box always sets its border width (the CSS default reserves no edge)', () => {
    expect(textboxBoxStyle(box({ borderColor: '000000' }))).toContain('border-width:1px')
    expect(textboxBoxStyle(box({ borderColor: '000000', borderWidthPx: 2 }))).toContain(
      'border-width:2px',
    )
  })

  it('an unstroked fixed-size box keeps its full text rectangle', () => {
    expect(textboxBoxStyle(box({ widthPx: 62, heightPx: 16 }))).not.toContain('border-width')
  })
})

describe('textboxBoxStyle z bands', () => {
  it('front floats rank above the text layer', () => {
    expect(textboxBoxStyle(box({ z: 3 }))).toContain('z-index:5')
    // rank floor: the front band never reaches the text layer at 0
    expect(textboxBoxStyle(box({ z: -10 }))).toContain('z-index:1')
  })

  it('unranked floats keep DOM stacking (no z-index)', () => {
    expect(textboxBoxStyle(box({}))).not.toContain('z-index')
  })

  it('behind floats stay in the negative band, ordered by rank', () => {
    expect(textboxBoxStyle(box({ behind: true }))).toContain('z-index:-1000')
    expect(textboxBoxStyle(box({ behind: true, z: 4 }))).toContain('z-index:-996')
    // band ceiling: a huge rank must not lift a behind box above the text
    expect(textboxBoxStyle(box({ behind: true, z: 5000 }))).toContain('z-index:-1')
  })

  it('non-floating boxes never get a z-index', () => {
    expect(textboxBoxStyle(box({ floating: false, z: 3 }))).not.toContain('z-index')
  })
})

describe('renderTextboxSpec paragraph line sizing', () => {
  const paraStyles = (paras: TextboxDisplay['paras']): HTMLElement[] => {
    const { dom } = DOMSerializer.renderSpec(document, renderTextboxSpec(box({ paras })) as never)
    return Array.from((dom as HTMLElement).querySelectorAll('.doc-textbox-para'))
  }

  // Word probe 2026-09-11: a space-only paragraph is sized by its mark, never the space run
  it('a space-only paragraph takes the Latin mark factor and no run strut', () => {
    const [sized, spaceOnly, marked] = paraStyles([
      { runs: [{ text: 'ab', sizeHalfPoints: 14 }] },
      { runs: [{ text: ' ', sizeHalfPoints: 8 }] },
      { runs: [{ text: ' ', sizeHalfPoints: 8 }], emptyRunSizeHalfPoints: 8 },
    ])
    expect(sized.style.getPropertyValue('--doc-strut')).toBe('7pt')
    expect(spaceOnly.style.getPropertyValue('--doc-strut')).toBe('')
    expect(spaceOnly.style.getPropertyValue('--doc-line-factor')).toBe(
      'var(--doc-line-factor-latin,1.2)',
    )
    expect(spaceOnly.style.fontSize).toBe('')
    expect(marked.style.fontSize).toBe('4pt')
  })
})

describe('renderTextboxSpec RTL paragraphs', () => {
  it('a w:bidi paragraph is RTL and isolates its Latin runs LTR like the editor', () => {
    const box: TextboxDisplay = { paras: [{ runs: [{ text: 'abc 123' }], bidi: true }] }
    const { dom } = DOMSerializer.renderSpec(document, renderTextboxSpec(box) as never)
    const p = (dom as HTMLElement).querySelector('.doc-textbox-para') as HTMLElement
    expect(p.getAttribute('style')).toMatch(/direction:\s*rtl.*unicode-bidi:\s*isolate/)
    expect(p.querySelector(':scope > span.doc-ltr-runs')).not.toBeNull()
  })
})

describe('findBehindBoxAt', () => {
  it('reaches a behind-text textbox under template fill dots while yielding to normal prose glyphs', () => {
    const prot = document.createElement('div')
    prot.className = 'doc-protected doc-protected-floating doc-protected-behind'
    const tb = document.createElement('div')
    tb.className = 'doc-textbox'
    tb.style.zIndex = '-1000'
    const stray = document.createElement('div')
    stray.className = 'doc-textbox-stray'
    const tn = document.createTextNode('Name: ..........')
    stray.appendChild(tn)
    prot.append(stray, tb)
    document.body.appendChild(prot)

    const origElementsFromPoint = document.elementsFromPoint
    const origCaretRangeFromPoint = document.caretRangeFromPoint
    try {
      document.elementsFromPoint = () => [stray, prot, tb]
      let offset = 10
      document.caretRangeFromPoint = () =>
        ({ startContainer: tn, startOffset: offset }) as unknown as Range
      // Mock getClientRects via Range.prototype so glyph bounds cover the probe point
      const origGetClientRects = Range.prototype.getClientRects
      Range.prototype.getClientRects = () =>
        [{ left: 0, right: 200, top: 0, bottom: 30 }] as unknown as DOMRectList
      try {
        // Point over fill dots passes through to the behind-text textbox
        expect(findBehindBoxAt(50, 15, { allowFillChars: true })).toBe(tb)
        // Point over actual prose characters ("Name") still lets text caret win
        offset = 2
        expect(findBehindBoxAt(50, 15, { allowFillChars: true })).toBeNull()
        // Alt-override (ignoreOverlay) still selects the behind box
        expect(findBehindBoxAt(50, 15, { allowFillChars: true, ignoreOverlay: true })).toBe(tb)
      } finally {
        Range.prototype.getClientRects = origGetClientRects
      }
    } finally {
      document.elementsFromPoint = origElementsFromPoint
      document.caretRangeFromPoint = origCaretRangeFromPoint
      prot.remove()
    }
  })
})
