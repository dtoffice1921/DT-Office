/**
 * Backspace right after a break-only paragraph (<w:p><w:r><w:br w:type="page"/>)
 * removes the break: the next block moves up with its own formatting.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { formattingMarksPluginKey } from '../src/renderer/editor/formatting-marks'
import type { TrackChangesStorage } from '../src/renderer/editor/revisions'

const live: Editor[] = []
afterEach(() => {
  for (const e of live.splice(0)) e.destroy()
})

const text = (t: string, attrs: Record<string, unknown> = {}) => ({
  type: 'docParagraph',
  attrs,
  content: [{ type: 'text', text: t }],
})
const pageBr = { type: 'hardBreak', attrs: { pageBreak: true } }
const breakPara = { type: 'docParagraph', attrs: { docxIndex: 1 }, content: [pageBr] }
const heading = text('5. Attachments', { docxIndex: 2, outlineLevel: 0, spaceBefore: 240 })

function open(content: object[]): Editor {
  const element = document.createElement('div')
  document.body.appendChild(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: { type: 'doc', content },
  })
  live.push(editor)
  return editor
}

/** caret at the start (or end) of the top-level block `index` */
function caret(editor: Editor, index: number, edge: 'start' | 'end' = 'start'): void {
  let pos = 0
  for (let i = 0; i < index; i++) pos += editor.state.doc.child(i).nodeSize
  const at = edge === 'start' ? pos + 1 : pos + editor.state.doc.child(index).nodeSize - 1
  editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, at)))
}

function press(editor: Editor, key: 'Backspace' | 'Delete'): void {
  editor.view.dom.dispatchEvent(
    new KeyboardEvent('keydown', { key, code: key, bubbles: true, cancelable: true }),
  )
}

const shape = (editor: Editor) =>
  editor.state.doc.content.content.map((n) =>
    n.content.content
      .map((c) => (c.isText ? c.text : c.attrs.pageBreak ? '[br]' : c.type.name))
      .join(''),
  )

describe('deleting a break-only paragraph', () => {
  it('Backspace at the start of the next block moves it up, formatting kept', () => {
    const editor = open([text('body', { docxIndex: 0 }), breakPara, heading])
    caret(editor, 2)
    const before = editor.state.doc.child(2).attrs
    press(editor, 'Backspace')
    expect(shape(editor)).toEqual(['body', '5. Attachments'])
    expect(editor.state.doc.child(1).attrs).toEqual(before)
    expect(editor.state.selection.$from.parent.textContent).toBe('5. Attachments')
    expect(editor.state.selection.$from.parentOffset).toBe(0)
    editor.commands.undo()
    expect(shape(editor)).toEqual(['body', '[br]', '5. Attachments'])
  })

  it('Delete at the end of the break paragraph does the same', () => {
    const editor = open([text('body'), breakPara, heading])
    caret(editor, 1, 'end')
    press(editor, 'Delete')
    expect(shape(editor)).toEqual(['body', '5. Attachments'])
    expect(editor.state.doc.child(1).attrs.outlineLevel).toBe(0)
  })

  it('leaves a paragraph with text before its break to the normal join', () => {
    const mixed = { type: 'docParagraph', content: [{ type: 'text', text: 'tail' }, pageBr] }
    const editor = open([mixed, heading])
    caret(editor, 1)
    press(editor, 'Backspace')
    expect(shape(editor)).toEqual(['tail[br]5. Attachments'])
  })

  it('never drops a break paragraph that also ends a section', () => {
    const editor = open([text('body'), breakPara, heading])
    editor.view.dispatch(
      editor.state.tr.setMeta(formattingMarksPluginKey, {
        on: false,
        breaks: new Map([[1, 'nextPage']]),
      }),
    )
    caret(editor, 2)
    press(editor, 'Backspace')
    expect(shape(editor)).toEqual(['body', '[br]5. Attachments'])
    expect(editor.state.doc.child(1).attrs.docxIndex).toBe(1)
  })

  it('takes a left indent away first, as before any other paragraph', () => {
    const editor = open([breakPara, text('indented', { indentLeft: 720 })])
    caret(editor, 1)
    press(editor, 'Backspace')
    expect(shape(editor)).toEqual(['[br]', 'indented'])
    press(editor, 'Backspace')
    expect(shape(editor)).toEqual(['indented'])
  })

  it('with track changes on, the break is marked, not removed', () => {
    const editor = open([text('body'), breakPara, heading])
    const storage = editor.storage.trackChanges as TrackChangesStorage
    storage.enabled = true
    caret(editor, 2)
    press(editor, 'Backspace')
    expect(shape(editor)).toEqual(['body', '[br]', '5. Attachments'])
    expect(editor.state.doc.child(1).attrs.paraMarkDel).toBeTruthy()
  })
})
