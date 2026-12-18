import { Editor } from '@tiptap/core'
import {
  parseDocx,
  readSections,
  type HeaderFooter,
  type ParsedDocFull,
} from '@dtoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocOptions } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { recordHfEdit, restoredHfEdits } from '../src/renderer/editor/hf-history'
import { movesPages } from '../src/renderer/editor/pagination-fast-path'
import { rebaseAttrsInPlace } from '../src/renderer/docx-index-rebase'
import { keepHistoryAcrossSave } from '../src/renderer/history-anchor-rebase'
import {
  docAttrRebaser,
  type SavedDocState,
  type SectionHistorySnapshot,
} from '../src/renderer/history-doc-attrs'

const p = (text: string, ppr = '') => `<w:p>${ppr}<w:r><w:t>${text}</w:t></w:r></w:p>`
const sect = (left: number) =>
  `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
const body = (head: string[], left = 1701) =>
  head.map((t) => p(t)).join('') +
  p('end one', `<w:pPr>${sect(left)}</w:pPr>`) +
  p('two') +
  sect(1134)

const open = async (xml: string) =>
  (await parseDocx(await buildDocx({ bodyXml: xml }))) as ParsedDocFull
const pm = (doc: ParsedDocFull) => blocksToPmDoc(doc.blocks, readSections(doc), pmDocOptions(doc))
const strip = (text: string): HeaderFooter => ({ text, paras: [{ runs: [{ text }] }] })

const stateOf = (doc: ParsedDocFull, sectionHfEdits: SavedDocState['sectionHfEdits'] = {}) => ({
  sections: readSections(doc),
  sectionHfEdits,
  hfLinks: {},
  docStrips: {
    header: null,
    footer: null,
    variants: {} as SavedDocState['docStrips']['variants'],
  },
  parsed: doc,
})

describe('docAttrRebaser', () => {
  it('moves footer edits onto the renumbered section and puts back what the save replaced', async () => {
    const before = await open(body(['a', 'b']))
    const after = await open(body(['a']))
    const oldEnd = readSections(before)[0]!.lastBlockIndex
    const newEnd = readSections(after)[0]!.lastBlockIndex
    expect(newEnd).not.toBe(oldEnd)
    const key = `${oldEnd}:footer`
    const r = docAttrRebaser(stateOf(before, { [key]: strip('B') }), after)

    expect(r.rebase('hfHistory', { [key]: strip('A') })).toEqual({
      [`${newEnd}:footer`]: strip('A'),
    })
    // nothing was pending then: the footer of the file before the save
    expect(r.rebase('hfHistory', {})).toEqual({ [`${newEnd}:footer`]: { text: '' } })
    // a section the saved file no longer has
    expect(r.rebase('hfHistory', { '99:footer': strip('A') })).toBeUndefined()
  })

  it('marks page setup dirty exactly where it differs from the saved file', async () => {
    const before = await open(body(['a', 'b']))
    const after = await open(body(['a'], 720)) // saved with narrow margins
    const snap = (doc: ParsedDocFull): SectionHistorySnapshot => ({
      section: readSections(doc)[1]!.settings,
      sections: readSections(doc),
      trailingStartType: null,
      sectionDirty: false,
      sectionsDirty: [],
      mirrorMargins: false,
      mirrorMarginsDirty: false,
    })
    const r = docAttrRebaser(stateOf(before), after)
    const undone = JSON.parse(r.rebase('sectionHistory', JSON.stringify(snap(before))) as string)
    expect(undone.sections[0].settings.marginLeft).toBe(1701)
    expect(undone.sections[0].lastBlockIndex).toBe(readSections(after)[0]!.lastBlockIndex)
    expect(undone.sectionsDirty).toEqual([0])
    expect(undone.sectionDirty).toBe(false)
  })
})

describe('undo of a footer edit', () => {
  it('survives a save that renumbers the blocks, without moving the caret', async () => {
    const before = await open(body(['a', 'b']))
    const after = await open(body(['a']))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: pm(before) as never,
    })
    try {
      const key = `${readSections(before)[0]!.lastBlockIndex}:footer`
      const edits = { [key]: strip('B') }
      recordHfEdit(editor, {}, edits)
      // delete "b"
      const size = editor.state.doc.child(0).nodeSize
      editor.commands.deleteRange({ from: size, to: size + editor.state.doc.child(1).nodeSize })
      const live = editor.state.doc
      const next = editor.schema.nodeFromJSON(pm(after))
      expect(rebaseAttrsInPlace(editor, next)).toBe(true)
      const attrs = docAttrRebaser(stateOf(before, edits), after)
      expect(keepHistoryAcrossSave(editor, live, next, [], attrs)).toBe(true)

      editor.commands.undo() // the deletion
      expect(editor.state.doc.child(1).textContent).toBe('b')
      editor.commands.setTextSelection(5)
      let restored: unknown = null
      editor.on('transaction', ({ transaction }) => {
        restored = restoredHfEdits(transaction) ?? restored
      })
      editor.commands.undo() // the footer
      const end = readSections(after)[0]!.lastBlockIndex
      expect(restored).toEqual({ [`${end}:footer`]: { text: '' } })
      expect(editor.state.selection.from).toBe(5)
      editor.commands.redo()
      expect(restored).toEqual({}) // the saved file itself
    } finally {
      editor.destroy()
    }
  })
})

describe('movesPages', () => {
  it('spots a page break set on a block, not typing or other formatting', async () => {
    const doc = await open(body(['a', 'b']))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: pm(doc) as never,
    })
    try {
      const at = editor.state.doc.child(0).nodeSize
      const set = (attrs: object) =>
        editor.state.tr.setNodeMarkup(at, undefined, {
          ...editor.state.doc.child(1).attrs,
          ...attrs,
        })
      expect(movesPages(set({ pageBreakBefore: true }))).toBe(true)
      expect(movesPages(set({ align: 'center' }))).toBe(false)
      expect(movesPages(editor.state.tr.insertText('x', at + 1))).toBe(false)
    } finally {
      editor.destroy()
    }
  })
})
