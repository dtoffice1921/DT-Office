import type { ChainedCommands, Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import { formattingMarksPluginKey } from './formatting-marks'

/**
 * Word's Ctrl+Enter / Insert→Page Break: the paragraph content AFTER the
 * caret starts the next page — no extra empty line. Inserting a fresh empty
 * break-paragraph left a blank line coupled to the break (deleting the line
 * killed the break). Mid-paragraph we split and the
 * second half takes the pageBreakBefore attribute; an empty second half
 * (caret at paragraph end) matches Word, whose break then lives on an empty
 * line at the next page top; at a paragraph start the block itself takes the
 * attribute. The DOCUMENT start is special: pagination deliberately ignores
 * breaks that land on a blank page except for a leading w:br on the first
 * content (Word's blank-first-page case), and the attribute alone would be a
 * no-op there — only that spot inserts a break character instead. Every path
 * dispatches once, so a single undo reverts the whole break.
 */
export function insertPageBreak(editor: Editor): boolean {
  const { $from, empty } = editor.state.selection
  const start = (): ChainedCommands => {
    const chain = editor.chain().focus()
    return empty ? chain : chain.deleteSelection()
  }
  const markCaretBlock = (chain: ChainedCommands): ChainedCommands =>
    chain.command(({ state, tr, dispatch }) => {
      const caret = state.selection.$from
      if (!caret.parent.isTextblock) return false
      if (!('pageBreakBefore' in caret.parent.attrs)) return false
      if (dispatch) {
        tr.setNodeMarkup(caret.before(caret.depth), undefined, {
          ...caret.parent.attrs,
          pageBreakBefore: true,
        })
        dispatch(tr.scrollIntoView())
      }
      return true
    })

  if ($from.parent.isTextblock && 'pageBreakBefore' in $from.parent.attrs) {
    if ($from.parentOffset === 0) {
      if ($from.before($from.depth) === 0) {
        return start()
          .insertContent({ type: 'hardBreak', attrs: { pageBreak: true } })
          .run()
      }
      return markCaretBlock(start()).run()
    }
    return markCaretBlock(start().splitBlock()).run()
  }
  // non-textblock contexts keep the explicit break paragraph
  return start()
    .insertContent({ type: 'docParagraph', attrs: { pageBreakBefore: true } })
    .run()
}

export function insertColumnBreak(editor: Editor): boolean {
  return editor.commands.insertContent({ type: 'hardBreak', attrs: { colBreak: true } })
}

/** Word's Layout > Breaks > Text Wrapping: a line break whose next line clears the floats */
export function insertTextWrappingBreak(editor: Editor): boolean {
  return editor.commands.insertContent({ type: 'hardBreak', attrs: { wrapBreak: true } })
}

/** a paragraph holding nothing but one page break (w:br w:type="page") */
function isPageBreakParagraph(node: PmNode | null | undefined): node is PmNode {
  return (
    node?.type.name === 'docParagraph' &&
    node.childCount === 1 &&
    node.firstChild!.type.name === 'hardBreak' &&
    node.firstChild!.attrs.pageBreak === true
  )
}

/**
 * Backspace at the start of the block after a break-only paragraph, or Delete
 * at that paragraph's end: the break goes and the next block moves up with its
 * own formatting. The default join kept the break inside the joined paragraph,
 * so nothing moved up, and gave a heading the break paragraph's formatting
 * (its outline level and spacing were lost).
 */
export function removePageBreakParagraph(editor: Editor, dir: -1 | 1): boolean {
  const { state } = editor
  const { $from, empty } = state.selection
  if (!empty || !$from.parent.isTextblock) return false
  const atEdge =
    dir === -1 ? $from.parentOffset === 0 : $from.parentOffset === $from.parent.content.size
  if (!atEdge) return false
  const $boundary = state.doc.resolve(dir === -1 ? $from.before() : $from.after())
  const breakPara = $boundary.nodeBefore
  if (!isPageBreakParagraph(breakPara) || !$boundary.nodeAfter?.isTextblock) return false
  // a paragraph that also ends a section carries that section's page setup
  const breaks = formattingMarksPluginKey.getState(state)?.meta.breaks
  if (breaks?.has(breakPara.attrs.docxIndex as number)) return false
  const from = $boundary.pos - breakPara.nodeSize
  return editor.commands.command(({ tr, dispatch }) => {
    if (dispatch) {
      tr.delete(from, $boundary.pos)
      tr.setSelection(TextSelection.create(tr.doc, from + 1)).scrollIntoView()
    }
    return true
  })
}
