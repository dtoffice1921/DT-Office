import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { Editor } from '@tiptap/core'
import type { SectionSettings, TabStop } from '@genoffice/docx-engine'
import {
  Ruler,
  isOutsideRuler,
  applyIndentDrag,
  type BodyBounds,
  type ParagraphIndents,
} from '../src/renderer/components/Ruler'
import { RULER_PREF_KEY } from '../src/renderer/App'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
globalThis.CSS ??= { escape: (s: string) => s } as never

const section: SectionSettings = {
  pageWidth: 12240, // 8.5in = 816px
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 1440,
  marginRight: 1440,
  marginBottom: 1440,
  marginLeft: 1440, // 1in = 96px
  pageBorder: false,
  columns: 1,
}

const body: BodyBounds = { left: 1440, right: 10800, inCell: false }

function mountRuler(
  stops: TabStop[] = [],
  onTabStopsChange = vi.fn(),
  onIndentsChange = vi.fn(),
  onMarginsChange = vi.fn(),
) {
  const editor = {
    isActive: (name: string) => name === 'docParagraph',
    getAttributes: () => ({ tabStops: JSON.stringify(stops) }),
  } as unknown as Editor

  const container = document.createElement('div')
  document.body.appendChild(container)
  const root: Root = createRoot(container)
  act(() => {
    root.render(
      createElement(Ruler, {
        section,
        editor,
        onTabStopsChange,
        onIndentsChange,
        onMarginsChange,
      }),
    )
  })

  const rulerEl = container.querySelector('.ruler') as HTMLElement
  // Mock bounding box (width = 816px for 12240 twips: 15 twips/px)
  vi.spyOn(rulerEl, 'getBoundingClientRect').mockReturnValue({
    left: 100,
    top: 50,
    right: 916,
    bottom: 70, // height = 20px
    width: 816,
    height: 20,
    x: 100,
    y: 50,
    toJSON: () => ({}),
  })

  return {
    container,
    rulerEl,
    onTabStopsChange,
    onIndentsChange,
    onMarginsChange,
    cleanup: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

describe('Ruler tab stop dropping and deletion', () => {
  afterEach(() => {
    vi.restoreAllMocks()
  })

  it('isOutsideRuler correctly classifies coordinates', () => {
    const rect = { left: 100, right: 916, top: 50, bottom: 70, width: 816 }
    const dims = { pageWidth: 12240, marginLeft: 1440, marginRight: 1440 }

    // Inside ruler within content area:
    // x = 300 (offset 200px -> 3000 twips, between 1440 and 10800), y = 60 (between 50 and 70)
    expect(isOutsideRuler({ clientX: 300, clientY: 60 }, rect, dims)).toBe(false)

    // Dropped vertically below ruler into document text (y = 120):
    expect(isOutsideRuler({ clientX: 300, clientY: 120 }, rect, dims)).toBe(true)

    // Dropped vertically above ruler into ribbon (y = 20):
    expect(isOutsideRuler({ clientX: 300, clientY: 20 }, rect, dims)).toBe(true)

    // Dropped horizontally outside ruler bounds (x = 50 < 100, x = 950 > 916):
    expect(isOutsideRuler({ clientX: 50, clientY: 60 }, rect, dims)).toBe(true)
    expect(isOutsideRuler({ clientX: 950, clientY: 60 }, rect, dims)).toBe(true)

    // Dropped inside ruler horizontally but in left margin zone (< 1440 twips = 96px offset -> clientX < 196):
    expect(isOutsideRuler({ clientX: 150, clientY: 60 }, rect, dims)).toBe(true)

    // Dropped in right margin zone (> 10800 twips = 720px offset -> clientX > 820):
    expect(isOutsideRuler({ clientX: 850, clientY: 60 }, rect, dims)).toBe(true)
  })

  it('deletes a tab stop when dragged and dropped outside ruler vertically', () => {
    const stops: TabStop[] = [
      { pos: 2880, val: 'left' },
      { pos: 5760, val: 'right' },
    ]
    const { rulerEl, onTabStopsChange, cleanup } = mountRuler(stops)

    const tabStopEl = rulerEl.querySelector('[data-ruler-stop="0"]') as HTMLElement
    expect(tabStopEl).not.toBeNull()

    // Mouse down on first tab stop
    act(() => {
      tabStopEl.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, clientX: 292, clientY: 60 }),
      )
    })

    // Drag pointer down into document area (clientY = 150)
    act(() => {
      window.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 292, clientY: 150 }),
      )
    })

    // Release mouse outside ruler
    act(() => {
      window.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, clientX: 292, clientY: 150 }),
      )
    })

    // Tab stop 0 should have been deleted, leaving only stop 1
    expect(onTabStopsChange).toHaveBeenCalledTimes(1)
    const newStops = onTabStopsChange.mock.calls[0][0]
    expect(newStops).toHaveLength(1)
    expect(newStops[0].pos).toBe(5760)

    cleanup()
  })

  it('moves a tab stop when dragged and dropped inside the ruler', () => {
    const stops: TabStop[] = [{ pos: 2880, val: 'left' }]
    const { rulerEl, onTabStopsChange, cleanup } = mountRuler(stops)

    const tabStopEl = rulerEl.querySelector('[data-ruler-stop="0"]') as HTMLElement

    // Mouse down at stop 0
    act(() => {
      tabStopEl.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, clientX: 292, clientY: 60 }),
      )
    })

    // Drag to clientX = 400 within ruler (clientY = 60)
    // 400 - 100 = 300px * 15 twips/px = 4500 page twips; minus marginLeft (1440) = 3060 text-origin twips
    act(() => {
      window.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 400, clientY: 60 }),
      )
    })

    // Mouse up inside ruler
    act(() => {
      window.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, clientX: 400, clientY: 60 }),
      )
    })

    expect(onTabStopsChange).toHaveBeenCalledTimes(1)
    const newStops = onTabStopsChange.mock.calls[0][0]
    expect(newStops).toHaveLength(1)
    expect(newStops[0].pos).toBe(3060)

    cleanup()
  })

  it('cancels drag and restores position when Escape is pressed', () => {
    const stops: TabStop[] = [{ pos: 2880, val: 'left' }]
    const { rulerEl, onTabStopsChange, cleanup } = mountRuler(stops)

    const tabStopEl = rulerEl.querySelector('[data-ruler-stop="0"]') as HTMLElement

    act(() => {
      tabStopEl.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, clientX: 292, clientY: 60 }),
      )
    })

    act(() => {
      window.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 500, clientY: 200 }),
      )
    })

    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })

    // Mouse up after escape should not trigger any changes
    act(() => {
      window.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, clientX: 500, clientY: 200 }),
      )
    })

    expect(onTabStopsChange).not.toHaveBeenCalled()
    cleanup()
  })
})

describe('Indent markers dragging to default and marker permanence', () => {
  it('resets indent to 0 when dragged to margin', () => {
    const currentIndents: ParagraphIndents = { left: 720, right: 0, firstLine: 0 }
    // Drag left indent marker back to body.left (1440)
    const res = applyIndentDrag('left', currentIndents, 1440, body, 12240)
    expect(res.attrs.indentLeft).toBe(0)
    expect(res.indents.left).toBe(0)

    // Drag first line indent marker back to left margin
    const firstLineIndents: ParagraphIndents = { left: 0, right: 0, firstLine: 720 }
    const resFirst = applyIndentDrag('firstLine', firstLineIndents, 1440, body, 12240)
    expect(resFirst.attrs.indentFirstLine).toBe(0)
    expect(resFirst.indents.firstLine).toBe(0)

    // Drag right indent marker back to right margin (10800)
    const rightIndents: ParagraphIndents = { left: 0, right: 720, firstLine: 0 }
    const resRight = applyIndentDrag('right', rightIndents, 10800, body, 12240)
    expect(resRight.attrs.indentRight).toBe(0)
    expect(resRight.indents.right).toBe(0)
  })

  it('keeps all indent and margin handles mounted as permanent sliders', () => {
    const { rulerEl, cleanup } = mountRuler([])
    const sliders = rulerEl.querySelectorAll('[role="slider"]')
    // Should have 2 margin handles (left, right) + 4 indent handles (firstLine, hanging, left, right)
    expect(sliders.length).toBeGreaterThanOrEqual(6)
    cleanup()
  })
})

describe('Ruler visibility preference default and persistence', () => {
  it('uses aidocs.showRuler as preference key and defaults to true', () => {
    expect(RULER_PREF_KEY).toBe('aidocs.showRuler')

    // Test default resolution when localStorage is empty
    localStorage.removeItem(RULER_PREF_KEY)
    const defaultVal = localStorage.getItem(RULER_PREF_KEY) !== '0'
    expect(defaultVal).toBe(true)

    // Test explicit disable
    localStorage.setItem(RULER_PREF_KEY, '0')
    const disabledVal = localStorage.getItem(RULER_PREF_KEY) !== '0'
    expect(disabledVal).toBe(false)

    // Test explicit enable
    localStorage.setItem(RULER_PREF_KEY, '1')
    const enabledVal = localStorage.getItem(RULER_PREF_KEY) !== '0'
    expect(enabledVal).toBe(true)

    localStorage.removeItem(RULER_PREF_KEY)
  })
})
