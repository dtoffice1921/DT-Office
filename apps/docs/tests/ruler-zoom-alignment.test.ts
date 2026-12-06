import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { Editor } from '@tiptap/core'
import type { SectionSettings, TabStop } from '@dtoffice/docx-engine'
import { Ruler } from '../src/renderer/components/Ruler'
import { docStyleCss } from '../src/renderer/doc-style-css'
import { setModuleLang } from '../src/renderer/i18n/locale'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
globalThis.CSS ??= { escape: (s: string) => s } as never

const section: SectionSettings = {
  pageWidth: 12240,
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 1440,
  marginRight: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  pageBorder: false,
  columns: 1,
}

function mountRuler(
  stops: TabStop[] = [],
  editorOver: Record<string, unknown> = {},
  onTabStopsChange = vi.fn(),
  onIndentsChange = vi.fn(),
  onMarginsChange = vi.fn(),
) {
  const editor = {
    isActive: (name: string) => name === 'docParagraph',
    getAttributes: () => ({ tabStops: JSON.stringify(stops) }),
    ...editorOver,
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
  return {
    container,
    onTabStopsChange,
    onIndentsChange,
    onMarginsChange,
    cleanup: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

describe('Ruler zoom handling', () => {
  afterEach(() => {
    vi.restoreAllMocks()
  })

  it('computes correct twips when clicking ruler under 150% zoom', () => {
    // 150% zoom: width = 816 CSS px, rect.width = 1224 client px
    const onTabStopsChange = vi.fn()
    const m = mountRuler([], {}, onTabStopsChange)
    const rulerEl = m.container.querySelector('.ruler') as HTMLElement
    expect(rulerEl).not.toBeNull()

    vi.spyOn(rulerEl, 'getBoundingClientRect').mockReturnValue({
      left: 100,
      top: 50,
      right: 1324,
      bottom: 70,
      width: 1224, // 816 * 1.5
      height: 20,
      x: 100,
      y: 50,
      toJSON: () => ({}),
    } as DOMRect)

    // Click at 1/3 across ruler: clientX = 100 + 408 = 508.
    // Page-relative: (408 / 1224) * 12240 = 4080 twips; minus marginLeft (1440) = 2640 twips.
    act(() => {
      rulerEl.dispatchEvent(
        new MouseEvent('click', { bubbles: true, cancelable: true, clientX: 508, clientY: 60 }),
      )
    })

    expect(onTabStopsChange).toHaveBeenCalledTimes(1)
    const committedStops = onTabStopsChange.mock.calls[0][0]
    expect(committedStops).toHaveLength(1)
    expect(committedStops[0].pos).toBe(2640)
    m.cleanup()
  })

  it('computes correct twips when dragging a tab stop under 150% zoom', () => {
    const initialStops: TabStop[] = [{ pos: 2880, val: 'left' }]
    const onTabStopsChange = vi.fn()
    const m = mountRuler(initialStops, {}, onTabStopsChange)
    const rulerEl = m.container.querySelector('.ruler') as HTMLElement
    const tabEl = m.container.querySelector('[data-ruler-stop="0"]') as HTMLElement
    expect(tabEl).not.toBeNull()

    vi.spyOn(rulerEl, 'getBoundingClientRect').mockReturnValue({
      left: 100,
      top: 50,
      right: 1324,
      bottom: 70,
      width: 1224, // 816 * 1.5
      height: 20,
      x: 100,
      y: 50,
      toJSON: () => ({}),
    } as DOMRect)

    // Start drag at clientX = 388 (pos 2880: 100 + 288)
    act(() => {
      tabEl.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: 388, clientY: 60 }),
      )
    })

    // Drag to clientX = 100 + 510 = 610 -> 510 / 1224 * 12240 = 5100 page twips -> 5100 - 1440 = 3660 text-origin twips
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, cancelable: true, clientX: 610, clientY: 60 }),
      )
    })

    act(() => {
      document.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, cancelable: true, clientX: 610, clientY: 60 }),
      )
    })

    expect(onTabStopsChange).toHaveBeenCalledTimes(1)
    const updated = onTabStopsChange.mock.calls[0][0]
    expect(updated[0].pos).toBe(3660)
    m.cleanup()
  })

  it('updates margin handle position live during margin drag', () => {
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      right: 816,
      bottom: 20,
      width: 816,
      height: 20,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect)

    const onMarginsChange = vi.fn()
    const m = mountRuler([], {}, vi.fn(), vi.fn(), onMarginsChange)
    const leftHandle = m.container.querySelector(
      '.ruler-margin-handle[data-side="left"]',
    ) as HTMLElement
    expect(leftHandle).not.toBeNull()

    act(() => {
      leftHandle.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: 96, clientY: 10 }),
      )
    })
    act(() => {
      document.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, cancelable: true, clientX: 144, clientY: 10 }),
      )
    })

    // Check live position updated on handle and zone
    expect(leftHandle.style.left).toBe('144px')
    expect((m.container.querySelector('.ruler-zone') as HTMLElement).style.width).toBe('144px')

    act(() => {
      document.dispatchEvent(
        new MouseEvent('mouseup', { bubbles: true, cancelable: true, clientX: 144, clientY: 10 }),
      )
    })

    expect(onMarginsChange).toHaveBeenCalledWith({ left: 2160, right: 1440 })
    m.cleanup()
  })
})

describe('Paragraph indent resolution via domAtPos fallback', () => {
  it('falls back to domAtPos when nodeDOM returns null', () => {
    setModuleLang('en')
    const paraEl = document.createElement('p')
    paraEl.style.marginInlineStart = '48px'
    paraEl.style.textIndent = '24px'
    document.body.appendChild(paraEl)

    const $from = {
      depth: 1,
      pos: 10,
      before: () => 0,
      node: () => ({ type: { name: 'docParagraph' } }),
    }
    const m = mountRuler(
      [],
      {
        getAttributes: () => ({ indentLeft: null, indentRight: null, indentFirstLine: null }),
        state: { selection: { $from } },
        view: {
          nodeDOM: () => null, // nodeDOM returns null
          domAtPos: () => ({ node: paraEl }), // domAtPos resolves element
        },
      },
      vi.fn(),
      vi.fn(),
    )

    const firstLineMarker = m.container.querySelector(
      '[aria-label="First Line Indent"]',
    ) as HTMLElement
    const leftMarker = m.container.querySelector('[aria-label="Left Indent"]') as HTMLElement

    // body.left = 1440, left = 48px * 15 = 720 twips, firstLine = 24px * 15 = 360 twips
    // leftMarker = body.left + left = 1440 + 720 = 2160
    // firstLineMarker = body.left + left + firstLine = 2160 + 360 = 2520
    expect(leftMarker.getAttribute('aria-valuenow')).toBe('2160')
    expect(firstLineMarker.getAttribute('aria-valuenow')).toBe('2520')

    m.cleanup()
    paraEl.remove()
  })
})

describe('docStyleCss font-weight standard mapping', () => {
  it('emits font-weight:700 for bold styles', () => {
    const styles = new Map<string, any>()
    styles.set('Heading1', {
      styleId: 'Heading1',
      name: 'heading 1',
      type: 'paragraph',
      display: { bold: true },
    })
    const css = docStyleCss({
      blocks: [],
      styles,
      docDefaults: {},
    } as never)
    expect(css).toContain('font-weight:700')
    expect(css).not.toContain('font-weight:600')
  })
})
