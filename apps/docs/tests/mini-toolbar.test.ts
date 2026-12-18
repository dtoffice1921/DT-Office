import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { editorExtensions, textboxSubExtensions } from '../src/renderer/editor/extensions'
import { setActiveSubEditor } from '../src/renderer/editor/active-editor'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { MiniToolbar, type MiniToolbarProps } from '../src/renderer/components/MiniToolbar'
import {
  computeMiniToolbarPosition,
  getVisibleEditorBounds,
  miniToolbarSelectionKey,
  resolveMiniToolbarTarget,
} from '../src/renderer/components/mini-toolbar-layout'

function makeEditor(text = 'alpha beta gamma', mountPoint?: HTMLElement): Editor {
  const el = document.createElement('div')
  mountPoint?.appendChild(el)
  return new Editor({
    element: el,
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: [{ type: 'text', text }],
        },
      ],
    },
  })
}

function makeSubEditor(text = 'textbox words'): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: textboxSubExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: [{ type: 'text', text }],
        },
      ],
    },
  })
}

function mockSelectionCoords(
  editor: Editor,
  rects: { start: number; end: number; top?: number; bottom?: number },
): void {
  const top = rects.top ?? 240
  const bottom = rects.bottom ?? 260
  ;(editor.view as unknown as { coordsAtPos: (pos: number) => unknown }).coordsAtPos = (
    pos: number,
  ) => {
    const x = pos <= editor.state.selection.from ? rects.start : rects.end
    return { left: x, right: x + 4, top, bottom }
  }
}

describe('mini-toolbar-layout', () => {
  it('resolves only for editable non-empty text selections and respects sub-editors', () => {
    const editor = makeEditor('hello world')
    editor.commands.setTextSelection(3)
    expect(
      resolveMiniToolbarTarget(editor, {
        hasDoc: true,
        editable: true,
        readMode: false,
        inkTool: 'select',
      }),
    ).toBeNull()

    editor.commands.setTextSelection({ from: 1, to: 6 })
    const target = resolveMiniToolbarTarget(editor, {
      hasDoc: true,
      editable: true,
      readMode: false,
      inkTool: 'select',
    })
    expect(target?.editor).toBe(editor)
    expect(target?.key).toBe('m:1:6')

    expect(
      resolveMiniToolbarTarget(editor, {
        hasDoc: true,
        editable: true,
        readMode: true,
        inkTool: 'select',
      }),
    ).toBeNull()
    expect(
      resolveMiniToolbarTarget(editor, {
        hasDoc: true,
        editable: false,
        readMode: false,
        inkTool: 'select',
      }),
    ).toBeNull()
    expect(
      resolveMiniToolbarTarget(editor, {
        hasDoc: true,
        editable: true,
        readMode: false,
        inkTool: 'pen',
      }),
    ).toBeNull()
    expect(
      resolveMiniToolbarTarget(editor, {
        hasDoc: true,
        editable: true,
        readMode: false,
        inkTool: 'select',
        ctxMenuOpen: true,
      }),
    ).toBeNull()

    const protEditor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docProtected',
            attrs: { blockType: 'image', imageDataUrl: 'data:image/png;base64,AA==' },
          },
        ],
      },
    })
    protEditor.view.dispatch(
      protEditor.state.tr.setSelection(NodeSelection.create(protEditor.state.doc, 0)),
    )
    expect(
      resolveMiniToolbarTarget(protEditor, {
        hasDoc: true,
        editable: true,
        readMode: false,
        inkTool: 'select',
      }),
    ).toBeNull()
    protEditor.destroy()

    const sub = makeSubEditor('inside shape')
    sub.commands.setTextSelection({ from: 1, to: 7 })
    setActiveSubEditor(sub)
    const subTarget = resolveMiniToolbarTarget(editor, {
      hasDoc: true,
      editable: true,
      readMode: false,
      inkTool: 'select',
    })
    expect(subTarget?.editor).toBe(sub)
    expect(subTarget?.key).toBe('s:1:7')

    setActiveSubEditor(null)
    sub.destroy()
    editor.destroy()
  })

  it('positions above selection, flips below near top/ribbon, clamps near edges, and hides off-screen', () => {
    const bounds = { left: 0, top: 140, right: 1000, bottom: 800 }
    const toolbarSize = { width: 280, height: 70 }

    const normal = computeMiniToolbarPosition({
      selectionRect: { left: 300, top: 300, right: 500, bottom: 320 },
      toolbarSize,
      bounds,
    })
    expect(normal).toEqual({ left: 260, top: 220 })
    expect(normal!.top + toolbarSize.height).toBeLessThanOrEqual(300)

    const nearTop = computeMiniToolbarPosition({
      selectionRect: { left: 300, top: 160, right: 500, bottom: 180 },
      toolbarSize,
      bounds,
    })
    expect(nearTop).toEqual({ left: 260, top: 190 })
    expect(nearTop!.top).toBeGreaterThanOrEqual(180)

    const nearLeft = computeMiniToolbarPosition({
      selectionRect: { left: 10, top: 300, right: 40, bottom: 320 },
      toolbarSize,
      bounds,
    })
    expect(nearLeft!.left).toBe(8)

    const nearRight = computeMiniToolbarPosition({
      selectionRect: { left: 960, top: 300, right: 990, bottom: 320 },
      toolbarSize,
      bounds,
    })
    expect(nearRight!.left).toBe(1000 - 280 - 8)

    const fullScreen = computeMiniToolbarPosition({
      selectionRect: { left: 200, top: 40, right: 600, bottom: 920 },
      headRect: { left: 450, top: 500, right: 460, bottom: 520 },
      toolbarSize,
      bounds,
    })
    expect(fullScreen).not.toBeNull()
    expect(fullScreen!.top).toBe(420)
    expect(fullScreen!.top).toBeGreaterThanOrEqual(bounds.top + 8)
    expect(fullScreen!.top + toolbarSize.height).toBeLessThanOrEqual(bounds.bottom - 8)

    expect(
      computeMiniToolbarPosition({
        selectionRect: { left: 200, top: 80, right: 400, bottom: 110 },
        toolbarSize,
        bounds,
      }),
    ).toBeNull()
    expect(
      computeMiniToolbarPosition({
        selectionRect: { left: 200, top: 820, right: 400, bottom: 840 },
        toolbarSize,
        bounds,
      }),
    ).toBeNull()

    const mockScroller = {
      getBoundingClientRect: () => ({
        left: 20,
        top: 148,
        right: 980,
        bottom: 760,
        width: 960,
        height: 612,
      }),
    } as unknown as Element
    expect(getVisibleEditorBounds(mockScroller, 1000, 800)).toEqual({
      left: 20,
      top: 148,
      right: 980,
      bottom: 760,
    })
  })
})

describe('MiniToolbar component', () => {
  let editor: Editor
  let editorHost: HTMLDivElement
  let host: HTMLDivElement
  let root: Root
  let penColor: string | null
  let penHighlight: string

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    Element.prototype.scrollIntoView = vi.fn()
    Object.defineProperty(window, 'innerWidth', { value: 1200, configurable: true })
    Object.defineProperty(window, 'innerHeight', { value: 900, configurable: true })
    editorHost = document.createElement('div')
    document.body.appendChild(editorHost)
    host = document.createElement('div')
    document.body.appendChild(host)
    root = createRoot(host)
    editor = makeEditor('alpha beta gamma', editorHost)
    penColor = 'FF0000'
    penHighlight = 'yellow'
  })

  afterEach(() => {
    act(() => root.unmount())
    host.remove()
    editor.destroy()
    editorHost.remove()
    vi.useRealTimers()
  })

  const renderToolbar = (overrides?: Partial<MiniToolbarProps>) => {
    const props: MiniToolbarProps = {
      editor,
      formatState: computeFormatState(editor),
      selectionKey: miniToolbarSelectionKey(editor),
      hasDoc: true,
      zoom: 100,
      readMode: false,
      inkTool: 'select',
      penColor,
      onPenColorChange: (c) => {
        penColor = c
      },
      penHighlight,
      onPenHighlightChange: (h) => {
        penHighlight = h
      },
      ...overrides,
    }
    act(() => root.render(createElement(MiniToolbar, props)))
  }

  const bar = () => host.querySelector<HTMLElement>('.mini-toolbar')

  it('stays hidden for a caret and appears when text is selected', () => {
    editor.commands.setTextSelection(4)
    mockSelectionCoords(editor, { start: 200, end: 200 })
    renderToolbar()
    expect(bar()).toBeNull()

    editor.commands.setTextSelection({ from: 7, to: 11 })
    mockSelectionCoords(editor, { start: 300, end: 360, top: 300, bottom: 320 })
    renderToolbar()
    expect(bar()).not.toBeNull()
  })

  it('appears when only the selection changed, not the formatting under it', () => {
    const formatState = computeFormatState(editor)
    const noop = () => {}
    const stable = { formatState, onPenColorChange: noop, onPenHighlightChange: noop }
    mockSelectionCoords(editor, { start: 300, end: 360, top: 300, bottom: 320 })
    editor.commands.setTextSelection(4)
    renderToolbar(stable)
    expect(bar()).toBeNull()

    editor.commands.setTextSelection({ from: 7, to: 11 })
    renderToolbar(stable)
    expect(bar()).not.toBeNull()
  })

  it('applies bold/italic/underline/highlight/color/font/size only to the selection and supports undo/redo', () => {
    editor.commands.setTextSelection({ from: 7, to: 11 }) // "beta"
    mockSelectionCoords(editor, { start: 300, end: 360, top: 300, bottom: 320 })
    renderToolbar()

    const rows = bar()!.querySelectorAll<HTMLElement>('.mini-toolbar-row')
    const row1Buttons = rows[0]!.querySelectorAll<HTMLButtonElement>('button.rb-icon')
    const growBtn = row1Buttons[0]!
    const shrinkBtn = row1Buttons[1]!
    const boldBtn = rows[1]!.querySelector<HTMLButtonElement>('button:has(> b)')!
    const italicBtn = rows[1]!.querySelector<HTMLButtonElement>('button:has(> i)')!
    const underlineBtn = rows[1]!.querySelector<HTMLButtonElement>('button:has(> u)')!
    const colorBtns = rows[1]!.querySelectorAll<HTMLButtonElement>('button.rb-color-btn')
    const highlightBtn = colorBtns[0]!
    const fontColorBtn = colorBtns[1]!

    // Buttons call preventDefault on mousedown so editor focus/selection is preserved
    const md = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
    boldBtn.dispatchEvent(md)
    expect(md.defaultPrevented).toBe(true)

    act(() => boldBtn.click())
    renderToolbar()
    expect(editor.state.selection.from).toBe(7)
    expect(editor.state.selection.to).toBe(11)
    expect(computeFormatState(editor).bold).toBe(true)

    act(() => italicBtn.click())
    act(() => underlineBtn.click())
    renderToolbar()
    expect(computeFormatState(editor).italic).toBe(true)
    expect(computeFormatState(editor).underline).toBe(true)

    // Unselected leading text ("alpha ") stays untouched
    const para = editor.state.doc.firstChild!
    expect(para.firstChild!.text).toBe('alpha ')
    expect(para.firstChild!.marks).toHaveLength(0)

    // Grow & Shrink font size (zh default list steps 10 -> 10.5 -> 10)
    vi.useFakeTimers()
    act(() => growBtn.click())
    renderToolbar()
    expect(computeFormatState(editor).fontSizePt).toBe(10.5)

    act(() => {
      editor.commands.undo()
    })
    renderToolbar()
    expect(computeFormatState(editor).fontSizePt).toBe(10)
    act(() => {
      editor.commands.redo()
    })
    renderToolbar()
    expect(computeFormatState(editor).fontSizePt).toBe(10.5)

    // Shrink button within coalesce window steps back on trailing flush
    act(() => {
      shrinkBtn.click()
      vi.advanceTimersByTime(350)
    })
    vi.useRealTimers()
    renderToolbar()
    expect(computeFormatState(editor).fontSizePt).toBe(10)

    // Highlight & Font Color apply without closing MiniToolbar
    act(() => highlightBtn.click())
    act(() => fontColorBtn.click())
    renderToolbar()
    expect(computeFormatState(editor).highlight).toBe('yellow')
    expect(computeFormatState(editor).textColor).toBe('FF0000')
    expect(bar()).not.toBeNull()

    // Font family input + Enter applies fontAscii cleanly
    const fontInput = bar()!.querySelector<HTMLInputElement>('input.mt-font-family')!
    const setNative = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    act(() => {
      fontInput.dispatchEvent(new FocusEvent('focus', { bubbles: true }))
      setNative.call(fontInput, 'Georgia')
      fontInput.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }))
      fontInput.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    renderToolbar()
    expect(computeFormatState(editor).fontFamily).toBe('Georgia')
  })

  it('closes sub-dropdown first on Escape, then closes the toolbar on second Escape and on outside click', () => {
    editor.commands.setTextSelection({ from: 7, to: 11 })
    mockSelectionCoords(editor, { start: 300, end: 360, top: 300, bottom: 320 })
    renderToolbar()

    const carets = bar()!.querySelectorAll<HTMLButtonElement>('button.rb-color-caret')
    act(() => carets[0]!.click())
    expect(host.querySelector('.color-palette-highlight')).not.toBeNull()

    // First Escape closes the open palette, keeps toolbar open
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(host.querySelector('.color-palette-highlight')).toBeNull()
    expect(bar()).not.toBeNull()

    // Clicking inside the toolbar does not dismiss it
    act(() => {
      bar()!.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))
    })
    expect(bar()).not.toBeNull()

    // Second Escape dismisses the Mini Toolbar while preserving selection
    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(bar()).toBeNull()
    expect(editor.state.selection.from).toBe(7)
    expect(editor.state.selection.to).toBe(11)

    // Moving to a new selection re-opens the toolbar
    editor.commands.setTextSelection({ from: 1, to: 6 })
    renderToolbar()
    expect(bar()).not.toBeNull()

    // Clicking outside closes the toolbar
    act(() => {
      document.body.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))
    })
    expect(bar()).toBeNull()
  })

  it('repositions on scroll and zoom changes and hides mid-drag until pointerup', () => {
    let topCoord = 300
    ;(editor.view as unknown as { coordsAtPos: (pos: number) => unknown }).coordsAtPos = (
      pos: number,
    ) => ({
      left: pos === 7 ? 300 : 360,
      right: pos === 7 ? 304 : 364,
      top: topCoord,
      bottom: topCoord + 20,
    })

    editor.commands.setTextSelection({ from: 7, to: 11 })
    renderToolbar({ zoom: 100 })
    const initialTop = parseFloat(bar()!.style.top)

    // Scroll updates position
    topCoord = 420
    act(() => {
      window.dispatchEvent(new Event('scroll', { bubbles: true }))
    })
    const scrolledTop = parseFloat(bar()!.style.top)
    expect(scrolledTop).toBeGreaterThan(initialTop)

    // Zoom change updates position
    topCoord = 240
    renderToolbar({ zoom: 150 })
    expect(parseFloat(bar()!.style.top)).toBeLessThan(scrolledTop)

    // Pointer drag inside ProseMirror suppresses toolbar until pointerup
    const pmDom = editor.view.dom
    act(() => {
      pmDom.dispatchEvent(new PointerEvent('pointerdown', { button: 0, bubbles: true }))
    })
    expect(bar()).toBeNull()
    act(() => {
      window.dispatchEvent(new PointerEvent('pointerup', { button: 0, bubbles: true }))
    })
    expect(bar()).not.toBeNull()

    // Deselecting text closes immediately
    act(() => {
      editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 3)))
    })
    renderToolbar({ zoom: 150 })
    expect(bar()).toBeNull()
  })
})
