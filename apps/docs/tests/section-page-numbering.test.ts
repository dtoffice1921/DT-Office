import { afterEach, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildBlankDocx, parseDocx, readSections, type SectionInfo } from '@dtoffice/docx-engine'
import { buildDocBytes, type FileActionContext } from '../src/renderer/file-actions'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { applyResolvedPageSetup, sectionBreakParagraphXml } from '../src/renderer/ai/page-setup'
import { patchPendingSectPr, sectionIndexAtBlock } from '../src/renderer/ai/pending-sections'
import { pageSetupIndex, editKey } from '../src/renderer/hf-sections'
import { pendingSectionEnd } from '../src/renderer/sectpr-rewrite'
import { pageNumbers, hfVariantOf } from '../src/renderer/pagination-hf'
import { hfPageNumberOnly } from '../src/renderer/editor/hf-dom'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { restingHfAreaVariant } from '../src/renderer/doc-state'

let editor: Editor
afterEach(() => editor?.destroy())

it('targets the strip section despite a different body caret or a deleted break', async () => {
  const [one] = readSections(await parseDocx(await buildBlankDocx()))
  const sections = [2, 5, 8].map((lastBlockIndex) => ({ ...one, lastBlockIndex }))
  expect(pageSetupIndex(sections, sections, 0, 2)).toBe(0)
  expect(pageSetupIndex(sections, sections.slice(1), 1, 0)).toBe(2)
  expect(pageSetupIndex(sections, sections, undefined, 1)).toBe(1)
  expect(
    restingHfAreaVariant('footer', { titlePg: true, evenOddHf: true, pageCount: 1, lastPageNo: 8 }),
  ).toBe('first')
})

it('saves a new break with different first page, PAGE footers and independent starts, then changes the earlier section', async () => {
  const parsed = await parseDocx(await buildBlankDocx())
  const [last] = readSections(parsed)
  const end = pendingSectionEnd(-1, null, last.lastBlockIndex)
  const created: SectionInfo = { ...last, lastBlockIndex: end, pendingBreak: true }
  const sections = [created, last]
  const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })
  editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        para('A'),
        {
          type: 'docProtected',
          attrs: {
            blockType: 'passthrough',
            label: 'Section break paragraph',
            genXml: sectionBreakParagraphXml(created.sectPrXml),
          },
        },
        para('B'),
      ],
    },
  })
  expect(sectionIndexAtBlock(editor.state.doc, sections, 2)).toBe(1)
  const xml = applyResolvedPageSetup(created.sectPrXml, {
    settings: created.settings,
    titlePg: true,
    pgNum: { start: 4, fmt: 'lowerRoman' },
  })
  expect(patchPendingSectPr(editor, sections, 0, xml)).toBe(true)
  created.sectPrXml = xml
  created.titlePg = true
  created.pageNumberStart = 4
  const ctx = {
    editor,
    doc: { parsed },
    sections,
    sectionsDirty: [],
    pgNumDirtySections: [],
    pgNumEdit: { start: 1 },
    titlePg: false,
    titlePgDirty: true,
    inkAnnotations: [],
    styleUpserts: {},
    hfLinks: {},
    sectionHfEdits: {
      [editKey(end, 'footer', 'first')]: hfPageNumberOnly('right'),
      [editKey(end, 'footer', 'default')]: hfPageNumberOnly('left'),
      [editKey(last.lastBlockIndex, 'footer', 'default')]: hfPageNumberOnly('center'),
    },
  } as unknown as FileActionContext
  const reopened = await parseDocx((await buildDocBytes(ctx))!)
  const saved = readSections(reopened)
  expect(saved).toHaveLength(2)
  expect(saved[0]).toMatchObject({ titlePg: true, pageNumberStart: 4, pageNumberFmt: 'lowerRoman' })
  expect(saved[1]).toMatchObject({ titlePg: false, pageNumberStart: 1 })
  const refs = [saved[0].footerRefs.first, saved[0].footerRefs.default, saved[1].footerRefs.default]
  expect(new Set(refs).size).toBe(3)
  expect(refs.map((id) => reopened.hfParts?.[id!]?.hasPageNumber)).toEqual([true, true, true])
  const slices = [0, 0, 1, 1].map((section, i) => ({ section, start: i, end: i + 1 }))
  expect(pageNumbers(slices, saved)).toEqual([4, 5, 1, 2])
  expect(hfVariantOf(saved[0].titlePg, true, true, 4)).toBe('first')

  editor.commands.setContent(blocksToPmDoc(reopened.blocks, saved) as never)
  const changed = await buildDocBytes({
    ...ctx,
    doc: { ...ctx.doc!, parsed: reopened },
    sectionHfEdits: {},
    sections: [{ ...saved[0], titlePg: false, pageNumberStart: 7 }, saved[1]],
    sectionsDirty: [0],
    pgNumDirtySections: [0],
    titlePg: true,
    pgNumEdit: {},
  })
  const next = readSections(await parseDocx(changed!))
  expect(next[0]).toMatchObject({ titlePg: false, pageNumberStart: 7 })
  expect(next[1].titlePg).toBe(true)
  expect(next[1].pageNumberStart).toBeUndefined()
  expect(pageNumbers(slices, next)).toEqual([7, 8, 9, 10])
})
