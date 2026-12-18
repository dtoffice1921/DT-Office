import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'

const TINY_PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

let editor: Editor | undefined

afterEach(() => {
  editor?.destroy()
  editor = undefined
  document.body.innerHTML = ''
})

/** text, picture, text — caret in the first paragraph */
function mount(): Editor {
  const host = document.createElement('div')
  document.body.append(host)
  editor = new Editor({
    element: host,
    extensions: editorExtensions,
    // jsdom has no text geometry to scroll to
    editorProps: { handleScrollToSelection: () => true },
    content: {
      type: 'doc',
      content: [
        { type: 'docParagraph', content: [{ type: 'text', text: 'before' }] },
        {
          type: 'docProtected',
          attrs: {
            blockType: 'image',
            imageDataUrl: TINY_PNG,
            imageWidthPx: 10,
            imageHeightPx: 10,
          },
        },
        { type: 'docParagraph', content: [{ type: 'text', text: 'after' }] },
      ],
    },
  })
  editor.view.focus()
  editor.commands.setTextSelection(1)
  return editor
}

/** move only the browser selection, as a key press does before selectionchange fires */
function selectInDom(ed: Editor): void {
  const paras = ed.view.dom.querySelectorAll('p')
  const text = (el: Element): Node =>
    document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode() as Node
  document.getSelection()!.setBaseAndExtent(text(paras[0]), 2, text(paras[paras.length - 1]), 3)
}

function fire(ed: Editor, type: 'copy' | 'cut'): { event: Event; html: string } {
  const data = new Map<string, string>()
  const event = new Event(type, { bubbles: true, cancelable: true })
  Object.defineProperty(event, 'clipboardData', {
    value: {
      clearData: () => data.clear(),
      setData: (k: string, v: string) => data.set(k, v),
      getData: (k: string) => data.get(k) ?? '',
    },
  })
  ed.view.dom.dispatchEvent(event)
  return { event, html: data.get('text/html') ?? '' }
}

describe('copy / cut right after a keyboard selection', () => {
  it.each(['copy', 'cut'] as const)('%s keeps the picture payload', (type) => {
    const ed = mount()
    selectInDom(ed)
    // the race: the browser shows a selection the editor state does not have yet
    expect(ed.state.selection.empty).toBe(true)

    const { event, html } = fire(ed, type)

    expect(event.defaultPrevented).toBe(true)
    expect(html).toContain('data-doc-protected-payload')
    expect(html).toContain('iVBORw0KGgo')
  })

  it('cut removes exactly the selected range', () => {
    const ed = mount()
    selectInDom(ed)
    fire(ed, 'cut')
    expect(ed.state.doc.textContent).toBe('beer')
  })

  it('leaves a plain caret copy to the browser', () => {
    const ed = mount()
    const { event } = fire(ed, 'copy')
    expect(event.defaultPrevented).toBe(false)
  })
})
