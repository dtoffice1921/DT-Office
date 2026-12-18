import type { HeaderFooter } from '@dtoffice/docx-engine'
import type { CommandProps, Editor } from '@tiptap/core'
import { UndoRedo } from '@tiptap/extensions'
import { closeHistory, isHistoryTransaction, redoNoScroll, undoNoScroll } from '@tiptap/pm/history'
import type { Transaction } from '@tiptap/pm/state'
import { DocAttrStep } from '@tiptap/pm/transform'
import { TRACK_IGNORE } from './revisions'

type Edits = Record<string, HeaderFooter>

// A nested editor owns its keystrokes. Once it closes, its completed edit is
// one undoable change in the body timeline (not a replacement of body text).
export function recordHfEdit(editor: Editor, before: Edits, after: Edits) {
  if (editor.state.doc.attrs.hfHistory !== before) {
    editor.view.dispatch(
      editor.state.tr
        .setDocAttribute('hfHistory', before)
        .setMeta(TRACK_IGNORE, true)
        .setMeta('addToHistory', false),
    )
  }
  editor.view.dispatch(
    closeHistory(editor.state.tr.setDocAttribute('hfHistory', after)).setMeta(TRACK_IGNORE, true),
  )
}

export function restoredHfEdits(tr: Transaction): Edits | null {
  if (
    !isHistoryTransaction(tr) ||
    !tr.steps.some((step) => step instanceof DocAttrStep && step.attr === 'hfHistory')
  )
    return null
  return tr.doc.attrs.hfHistory ?? null
}

export function runHfHistory(editor: Editor, redo: boolean) {
  const command = redo ? redoNoScroll : undoNoScroll
  return command(editor.state, editor.view.dispatch)
}

/**
 * Header/footer and page-setup edits are steps that leave the body text alone.
 * Taking one back keeps the caret and the view: the caret the step recorded is
 * wherever the body's last was, often many pages from the strip being edited.
 */
function runBodyHistory({ state, tr, dispatch }: CommandProps, redo: boolean): boolean {
  const caret = state.selection.getBookmark()
  const command = redo ? redoNoScroll : undoNoScroll
  if (!command(state, dispatch)) return false
  if (!dispatch) return true
  if (tr.steps.length > 0 && tr.steps.every((step) => step instanceof DocAttrStep)) {
    tr.setSelection(caret.resolve(tr.doc))
  } else tr.scrollIntoView()
  return true
}

export const DocUndoRedo = UndoRedo.extend({
  addCommands() {
    return {
      undo: () => (props) => runBodyHistory(props, false),
      redo: () => (props) => runBodyHistory(props, true),
    }
  },
})
