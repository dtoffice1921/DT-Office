import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@dtoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setSelectionAlign } from '../src/renderer/editor/direction'
import {
  setTableAlignment,
  updateSelectedTableAttrs,
} from '../src/renderer/editor/table-properties'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'

const NARROW_TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/>' +
  '<w:tblW w:w="4500" w:type="dxa"/><w:tblLayout w:type="fixed"/>' +
  '</w:tblPr><w:tblGrid><w:gridCol w:w="2250"/><w:gridCol w:w="2250"/></w:tblGrid>' +
  '<w:tr>' +
  '<w:tc><w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>Left cell</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Right cell</w:t></w:r></w:p></w:tc>' +
  '</w:tr></w:tbl>'

async function openNarrowTable() {
  const parsed = await parseDocx(await buildDocx({ bodyXml: NARROW_TABLE }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { editor, parsed }
}

function cellParaAligns(editor: Editor): Array<string | null> {
  const out: Array<string | null> = []
  editor.state.doc.firstChild!.descendants((n) => {
    if (n.type.name === 'docParagraph') out.push((n.attrs.align as string | null) ?? null)
  })
  return out
}

describe('table alignment vs cell paragraph alignment', () => {
  it('centers the table itself on whole-table NodeSelection without changing cell text alignment', async () => {
    const { editor, parsed } = await openNarrowTable()
    const beforeCellAligns = cellParaAligns(editor)

    // Select the whole table (same selection created by table move handle / Select Table)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))

    expect(setSelectionAlign(editor, 'center')).toBe(true)

    const table = editor.state.doc.firstChild!
    expect(table.attrs.tblAlign).toBe('center')
    // Cell paragraph alignments must stay completely untouched
    expect(cellParaAligns(editor)).toEqual(beforeCellAligns)
    // NodeSelection stays on the table
    expect(editor.state.selection instanceof NodeSelection).toBe(true)
    expect((editor.state.selection as NodeSelection).node.type.name).toBe('docTable')

    // Rendered DOM carries real horizontal centering margins
    const tableDom = editor.view.dom.querySelector('table.doc-table') as HTMLElement
    expect(tableDom.getAttribute('style')).toContain('margin-left:')

    // Ribbon format state reflects whole-table selection and centered table alignment
    const fs = computeFormatState(editor)
    expect(fs.tableSelected).toBe(true)
    expect(fs.tableAlign).toBe('center')

    // Round-trips cleanly to OOXML <w:tblPr><w:jc w:val="center"/>
    const plan = pmDocToSavePlan(editor.getJSON() as unknown as PmNode, parsed.blocks)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(reparsed.blocks[0].table?.align).toBe('center')
    expect(reparsed.blocks[0].originalXml).toContain('<w:jc w:val="center"/>')

    editor.destroy()
  })

  it('ignores justify on whole-table NodeSelection without modifying table or cell alignment', async () => {
    const { editor } = await openNarrowTable()
    const beforeCellAligns = cellParaAligns(editor)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))

    expect(setSelectionAlign(editor, 'justify')).toBe(false)
    expect(editor.state.doc.firstChild!.attrs.tblAlign).toBeNull()
    expect(cellParaAligns(editor)).toEqual(beforeCellAligns)

    editor.destroy()
  })

  it('keeps paragraph alignment scoped to cell text when caret is inside a cell', async () => {
    const { editor } = await openNarrowTable()
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(2))),
    )

    expect(setSelectionAlign(editor, 'center')).toBe(true)

    // Table position did not change; only the active cell paragraph centered
    expect(editor.state.doc.firstChild!.attrs.tblAlign).toBeNull()
    expect(cellParaAligns(editor)[0]).toBe('center')
    expect(cellParaAligns(editor)[1]).toBe('right')

    editor.destroy()
  })

  it('setTableAlignment centers the table from a cell caret without altering cell text alignment', async () => {
    const { editor } = await openNarrowTable()
    const beforeCellAligns = cellParaAligns(editor)
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(2))),
    )

    expect(setTableAlignment('center')(editor.state, editor.view.dispatch)).toBe(true)
    expect(editor.state.doc.firstChild!.attrs.tblAlign).toBe('center')
    expect(cellParaAligns(editor)).toEqual(beforeCellAligns)

    // Also works when clearing previously floated horizontal positioning
    expect(
      updateSelectedTableAttrs({
        tblFloat: 'left',
        tblFloatSource: 'left',
        tblFloatXTwips: 720,
      })(editor.state, editor.view.dispatch),
    ).toBe(true)
    expect(setTableAlignment('center')(editor.state, editor.view.dispatch)).toBe(true)
    expect(editor.state.doc.firstChild!.attrs).toMatchObject({
      tblAlign: 'center',
      tblFloat: null,
      tblFloatXTwips: null,
    })

    editor.destroy()
  })
})
