import { afterEach, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { DOMParser as PmDOMParser } from '@tiptap/pm/model'
import { AllSelection } from '@tiptap/pm/state'
import {
  buildBlankDocx,
  DEFAULT_SECTION,
  type SectionInfo,
  parseDocx,
  readSections,
  saveDocx,
} from '@dtoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  copyPageLayout,
  pastedPageLayout,
  restorePageBreaks,
} from '../src/renderer/editor/clipboard-layout'
import { pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'

const paper = {
  ...DEFAULT_SECTION,
  pageWidth: 16838,
  pageHeight: 11906,
  orientation: 'landscape' as const,
  marginLeft: 720,
  marginRight: 720,
}
const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
})
function mount(sections: SectionInfo[] = []) {
  const ed = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    editorProps: {
      transformCopied: (slice, view) => copyPageLayout(slice, view.state, paper, true, sections),
    },
    content: { type: 'doc', content: [{ type: 'docParagraph' }] },
  })
  editors.push(ed)
  return ed
}

function copy(source: Editor) {
  const { dom } = source.view.serializeForClipboard(source.state.selection.content())
  return new DOMParser().parseFromString(dom.innerHTML, 'text/html').body
}

it('copies paper and margins with a wide fixed table across windows, then saves on the source paper', async () => {
  const source = mount()
  const target = mount()
  source.commands.setContent({
    type: 'doc',
    content: [
      {
        type: 'docParagraph',
        attrs: { indentLeft: 480, align: 'right' },
        content: [{ type: 'text', text: '  Lớp  12' }],
      },
      {
        type: 'docTable',
        attrs: { widthPx: 980, colWidthsPct: [40, 60], tblFixedLayout: true },
        content: [
          {
            type: 'docTableRow',
            content: ['A', 'B'].map((text) => ({
              type: 'docTableCell',
              content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
            })),
          },
        ],
      },
    ],
  })
  source.view.dispatch(source.state.tr.setSelection(new AllSelection(source.state.doc)))
  const body = copy(source)
  const layout = pastedPageLayout(body, target.state, true, DEFAULT_SECTION)
  expect(layout).toMatchObject({ section: paper, mirror: true })
  expect(pastedPageLayout(body, target.state, false, DEFAULT_SECTION)).toBeNull()
  const parsed = PmDOMParser.fromSchema(target.schema).parse(body, { preserveWhitespace: true })
  target.view.dispatch(
    target.state.tr.replaceWith(0, target.state.doc.content.size, parsed.content),
  )
  expect(target.state.doc.child(0).attrs).toMatchObject({ align: 'right', indentLeft: 480 })
  expect(target.state.doc.child(0).textContent).toBe('  Lớp  12')
  const table = target.state.doc.child(1)
  expect(table.attrs).toMatchObject({ widthPx: 980, colWidthsPct: [40, 60], tblFixedLayout: true })
  expect(table.attrs.widthPx * 15).toBeLessThanOrEqual(
    paper.pageWidth - paper.marginLeft - paper.marginRight,
  )
  expect(pastedPageLayout(body, target.state, true, DEFAULT_SECTION)).toBeNull()
  const blank = await parseDocx(await buildBlankDocx())
  const plan = pmDocToSavePlan(target.getJSON() as PmNode, blank.blocks)
  const saved = await parseDocx(
    await saveDocx(blank, plan.saveBlocks, { section: layout!.section }),
  )
  expect(readSections(saved)[0].settings).toMatchObject({
    pageWidth: 16838,
    marginLeft: 720,
    orientation: 'landscape',
  })
  expect(saved.blocks.find((b) => b.originalXml?.includes('<w:tbl>'))?.originalXml).toContain(
    '14700',
  )
})

it('leaves the receiving layout alone on partial selections and malformed metadata', () => {
  const source = mount()
  source.commands.insertContent('abcdef')
  source.commands.setTextSelection({ from: 2, to: 5 })
  expect(copy(source).querySelector('[data-dt-page-layout]')).toBeNull()
  source.commands.selectAll()
  const body = copy(source)
  const marker = body.querySelector('[data-dt-page-layout]')!
  marker.setAttribute('data-dt-page-layout', JSON.stringify({ ...paper, marginRight: 50000 }))
  expect(pastedPageLayout(body, mount().state, true, DEFAULT_SECTION)).toBeNull()
})

it('keeps portrait and landscape sections separate across a text-bearing break on save', async () => {
  const blank = await parseDocx(await buildBlankDocx())
  const [last] = readSections(blank)
  const source = mount([
    { ...last, lastBlockIndex: 4, settings: DEFAULT_SECTION },
    { ...last, lastBlockIndex: 8, settings: paper, startType: 'continuous' },
  ])
  source.commands.setContent({
    type: 'doc',
    content: ['Portrait', 'Landscape'].map((text, i) => ({
      type: 'docParagraph',
      attrs: { docxIndex: i + 4 },
      content: [{ type: 'text', text }],
    })),
  })
  source.commands.selectAll()
  const body = copy(source)
  const target = mount()
  const layout = pastedPageLayout(body, target.state, true, last.settings)!
  const { content, sections } = restorePageBreaks(
    PmDOMParser.fromSchema(target.schema).parse(body).content,
    layout,
    last,
  )
  expect(sections).toHaveLength(2)
  target.view.dispatch(target.state.tr.replaceWith(0, target.state.doc.content.size, content))
  expect(target.state.doc.textContent).toBe('PortraitLandscape')
  const plan = pmDocToSavePlan(target.getJSON() as PmNode, blank.blocks)
  const saved = await parseDocx(
    await saveDocx(blank, plan.saveBlocks, {
      section: layout.section,
      sectionStartType: layout.startType,
    }),
  )
  const opened = readSections(saved)
  expect(opened.map((s) => s.settings.orientation)).toEqual(['portrait', 'landscape'])
  expect(opened[1].startType).toBe('continuous')
})
