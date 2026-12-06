import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import type { SectionSettings, TabStop } from '@dtoffice/docx-engine'
import { Ruler, VerticalRuler } from '../src/renderer/components/Ruler'
import { MarginDialog } from '../src/renderer/components/MarginDialog'
import { TabsDialog } from '../src/renderer/components/TabsDialog'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { LocaleProvider, setModuleLang } from '../src/renderer/i18n/locale'
import { setMeasurementUnit } from '../src/renderer/units'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
Object.assign(window, { desktop: { onLanguageChanged: () => () => undefined } })

const baseSection: SectionSettings = {
  pageWidth: 12240,
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 1440,
  marginRight: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  gutter: 0,
  headerDist: 720,
  footerDist: 720,
  pageBorder: false,
  columns: 1,
}

const editors: Editor[] = []
afterEach(() => {
  for (const ed of editors) ed.destroy()
  editors.length = 0
  setModuleLang('en')
  setMeasurementUnit(null)
  vi.restoreAllMocks()
})

function mountEl(el: ReturnType<typeof createElement>) {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root: Root = createRoot(container)
  act(() => {
    root.render(createElement(LocaleProvider, { initial: 'en', children: el }))
  })
  return {
    container,
    cleanup: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

function makeEditor(stops: TabStop[] = []): Editor {
  const ed = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: {
            docxIndex: null,
            tabStops: stops.length ? JSON.stringify(stops) : null,
          },
          content: [{ type: 'text', text: 'Hello world' }],
        },
      ],
    },
  })
  editors.push(ed)
  return ed
}

describe('VerticalRuler', () => {
  it('stays pinned without horizontal page-pixel left positioning, scales with zoom, preserves selection, and opens Margins on double-click', () => {
    setModuleLang('en')
    setMeasurementUnit('in')
    const onDoubleClick = vi.fn()
    const { container, cleanup } = mountEl(
      createElement(VerticalRuler, {
        pages: [{ pageIndex: 0, topPx: 0, section: baseSection }],
        zoom: 150,
        trackOffsetY: -42,
        onDoubleClick,
      }),
    )
    const viewport = container.querySelector('.vruler-viewport') as HTMLElement
    const track = container.querySelector('.vruler-track') as HTMLElement
    const page = container.querySelector('.vruler-page') as HTMLElement
    expect(viewport).not.toBeNull()
    expect(viewport.style.left).toBe('')
    expect(track.style.transform).toBe('translate3d(0, -42px, 0)')
    expect(page).not.toBeNull()
    expect(page.style.height).toBe(`${(15840 / 15) * 1.5}px`)
    const zones = page.querySelectorAll<HTMLElement>('.vruler-zone')
    expect(zones).toHaveLength(2)
    expect(zones[0]!.style.height).toBe(`${(1440 / 15) * 1.5}px`)
    expect(page.querySelectorAll('.vruler-num').length).toBeGreaterThanOrEqual(8)

    const downEv = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
    act(() => {
      page.dispatchEvent(downEv)
    })
    expect(downEv.defaultPrevented).toBe(true)

    const railDownEv = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
    act(() => {
      viewport.dispatchEvent(railDownEv)
    })
    expect(railDownEv.defaultPrevented).toBe(true)

    act(() => {
      page.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }))
    })
    expect(onDoubleClick).toHaveBeenCalledTimes(1)

    act(() => {
      viewport.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }))
    })
    expect(onDoubleClick).toHaveBeenCalledTimes(2)
    cleanup()
  })
})

describe('Tab stop vs indent marker distinction & selection preservation', () => {
  it('double-clicking left/right tab stops opens TabsDialog, while double-clicking indent markers does not', () => {
    setModuleLang('en')
    const stops: TabStop[] = [
      { pos: 1440, val: 'left' },
      { pos: 7200, val: 'right' },
    ]
    const ed = makeEditor(stops)
    const onOpenTabsDialog = vi.fn()
    const onIndentsChange = vi.fn()
    const { container, cleanup } = mountEl(
      createElement(Ruler, {
        section: baseSection,
        editor: ed,
        onTabStopsChange: vi.fn(),
        onIndentsChange,
        onOpenTabsDialog,
      }),
    )

    const leftStop = container.querySelector('[data-ruler-stop="0"]') as HTMLElement
    const rightStop = container.querySelector('[data-ruler-stop="1"]') as HTMLElement
    expect(leftStop).not.toBeNull()
    expect(rightStop).not.toBeNull()

    act(() => {
      leftStop.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }))
    })
    expect(onOpenTabsDialog).toHaveBeenLastCalledWith(stops[0])

    act(() => {
      rightStop.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }))
    })
    expect(onOpenTabsDialog).toHaveBeenLastCalledWith(stops[1])

    onOpenTabsDialog.mockClear()
    for (const cls of [
      '.ruler-ind-firstLine',
      '.ruler-ind-hanging',
      '.ruler-ind-left',
      '.ruler-ind-right',
    ]) {
      const ind = container.querySelector(cls) as HTMLElement
      expect(ind).not.toBeNull()
      act(() => {
        ind.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }))
      })
    }
    expect(onOpenTabsDialog).not.toHaveBeenCalled()

    // Clicking ruler & tab-type button prevents focus loss (mousedown defaultPrevented)
    const ruler = container.querySelector('.ruler') as HTMLElement
    const btn = container.querySelector('.ruler-tab-type') as HTMLElement
    const ev1 = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
    const ev2 = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
    act(() => {
      ruler.dispatchEvent(ev1)
      btn.dispatchEvent(ev2)
    })
    expect(ev1.defaultPrevented).toBe(true)
    expect(ev2.defaultPrevented).toBe(true)
    cleanup()
  })

  it('dragging an indent marker outside ruler still updates indents rather than deleting anything', () => {
    setModuleLang('en')
    const ed = makeEditor([{ pos: 2880, val: 'left' }])
    const onTabStopsChange = vi.fn()
    const onIndentsChange = vi.fn()
    const { container, cleanup } = mountEl(
      createElement(Ruler, {
        section: baseSection,
        editor: ed,
        onTabStopsChange,
        onIndentsChange,
      }),
    )
    const ruler = container.querySelector('.ruler') as HTMLElement
    vi.spyOn(ruler, 'getBoundingClientRect').mockReturnValue({
      left: 0,
      top: 0,
      right: 816,
      bottom: 22,
      width: 816,
      height: 22,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    } as DOMRect)

    const firstLine = container.querySelector('.ruler-ind-firstLine') as HTMLElement
    act(() => {
      firstLine.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, clientX: 96, clientY: 4 }),
      )
    })
    act(() => {
      window.dispatchEvent(
        new MouseEvent('mousemove', { bubbles: true, clientX: 144, clientY: 160 }),
      )
    })
    act(() => {
      window.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, clientX: 144, clientY: 160 }))
    })
    expect(onTabStopsChange).not.toHaveBeenCalled()
    expect(onIndentsChange).toHaveBeenCalledWith({ indentFirstLine: 720 })
    cleanup()
  })
})

describe('TabsDialog', () => {
  it('views, adds, updates position, clears, and preserves inherited clear stops', () => {
    setModuleLang('en')
    setMeasurementUnit('in')
    const stops: TabStop[] = [
      { pos: 1440, val: 'left' },
      { pos: 4320, val: 'right', inherited: true },
    ]
    const ed = makeEditor(stops)
    const onTabStopsChange = vi.fn()
    const onClose = vi.fn()
    const { container, cleanup } = mountEl(
      createElement(TabsDialog, {
        editor: ed,
        pageWidth: 12240,
        bodyLeft: 1440,
        initialStop: stops[0],
        onTabStopsChange,
        onClose,
      }),
    )

    const rows = () => [...container.querySelectorAll<HTMLButtonElement>('.tabs-dlg-item')]
    expect(rows()).toHaveLength(2)
    expect(rows()[0]!.classList.contains('active')).toBe(true)

    // Change position of selected stop (1" -> 2") and update
    const posInput = container.querySelector<HTMLInputElement>('.tabs-dlg-left input')!
    expect(posInput.value).toBe('1"')
    act(() => {
      posInput.focus()
      posInput.value = '2"'
      posInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    const updateBtn = [...container.querySelectorAll('button')].find(
      (b) => b.textContent === 'Update',
    )!
    act(() => updateBtn.click())
    expect(rows()[0]!.textContent).toContain('2"')

    // Select the inherited stop (3") and clear it -> should emit a clear stop on OK
    act(() => rows()[1]!.click())
    const clearBtn = [...container.querySelectorAll('button')].find(
      (b) => b.textContent === 'Clear',
    )!
    act(() => clearBtn.click())
    expect(rows()).toHaveLength(1)

    // Add a new center stop at 4" with dot leader
    act(() => {
      posInput.value = '4"'
      posInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    const centerRadio = container.querySelector<HTMLInputElement>(
      'input[name="tab-align"][value="center"]',
    )!
    const dotRadio = container.querySelector<HTMLInputElement>(
      'input[name="tab-leader"][value="dot"]',
    )!
    act(() => {
      centerRadio.click()
      dotRadio.click()
    })
    const setBtn = [...container.querySelectorAll('button')].find((b) => b.textContent === 'Set')!
    act(() => setBtn.click())
    expect(rows()).toHaveLength(2)

    const okBtn = container.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')!
    act(() => okBtn.click())
    expect(onTabStopsChange).toHaveBeenCalledWith([
      { pos: 2880, val: 'left' },
      { pos: 4320, val: 'clear' },
      { pos: 5760, val: 'center', leader: 'dot' },
    ])
    expect(onClose).toHaveBeenCalledTimes(1)
    cleanup()
  })
})

describe('MarginDialog section & scope support', () => {
  it('loads current section values including gutter/header/footer/orientation and applies chosen scope', () => {
    setModuleLang('en')
    setMeasurementUnit('in')
    const sec: SectionSettings = {
      ...baseSection,
      marginLeft: 2160, // 1" margin + 0.5" gutter
      gutter: 720,
      headerDist: 720,
      footerDist: 720,
      orientation: 'portrait',
    }
    const onApplySection = vi.fn()
    const onClose = vi.fn()
    const { container, cleanup } = mountEl(
      createElement(MarginDialog, {
        margins: { top: 1440, right: 1440, bottom: 1440, left: 2160 },
        mirror: false,
        pageWidth: sec.pageWidth,
        pageHeight: sec.pageHeight,
        section: sec,
        multiSection: true,
        onApplySection,
        onClose,
      }),
    )

    const leftInput = container.querySelector<HTMLInputElement>('input[aria-label="Left"]')!
    const gutterInput = container.querySelector<HTMLInputElement>('input[aria-label="Gutter"]')!
    const scopeSelect = container.querySelector<HTMLSelectElement>('select[aria-label="Apply to"]')!
    expect(leftInput.value).toBe('1"')
    expect(gutterInput.value).toBe('0.5"')
    expect(scopeSelect.value).toBe('section')

    act(() => {
      scopeSelect.value = 'document'
      scopeSelect.dispatchEvent(new Event('change', { bubbles: true }))
    })
    const okBtn = container.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')!
    act(() => okBtn.click())

    expect(onApplySection).toHaveBeenCalledWith({
      margins: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
      mirror: false,
      gutter: 720,
      headerDist: 720,
      footerDist: 720,
      orientation: 'portrait',
      scope: 'document',
    })
    expect(onClose).toHaveBeenCalledTimes(1)
    cleanup()
  })
})

describe('DocDocument sectionHistory undo/redo', () => {
  it('undoes and redoes sectionHistory attribute changes in ProseMirror history', () => {
    const ed = makeEditor()
    expect(ed.can().undo()).toBe(false)

    act(() => {
      ed.view.dispatch(
        ed.state.tr
          .setDocAttribute('sectionHistory', JSON.stringify({ step: 0 }))
          .setMeta('addToHistory', false),
      )
      ed.view.dispatch(ed.state.tr.setDocAttribute('sectionHistory', JSON.stringify({ step: 1 })))
    })
    expect(ed.state.doc.attrs.sectionHistory).toBe(JSON.stringify({ step: 1 }))
    expect(ed.can().undo()).toBe(true)

    act(() => {
      ed.commands.undo()
    })
    expect(ed.state.doc.attrs.sectionHistory).toBe(JSON.stringify({ step: 0 }))
    expect(ed.can().redo()).toBe(true)

    act(() => {
      ed.commands.redo()
    })
    expect(ed.state.doc.attrs.sectionHistory).toBe(JSON.stringify({ step: 1 }))
  })
})
