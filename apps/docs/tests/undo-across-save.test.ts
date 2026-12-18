import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { Slice, Fragment } from '@tiptap/pm/model'
import { ReplaceStep, AddMarkStep } from '@tiptap/pm/transform'
import { parseDocx, readSections, saveDocx, type ParsedDocFull } from '@dtoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  blocksToPmDoc,
  pmDocOptions,
  pmDocToSavePlan,
  type PmNode,
} from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { rebaseAttrsInPlace } from '../src/renderer/docx-index-rebase'
import {
  keepHistoryAcrossSave,
  rebaseHistoryStep,
  savedAnchors,
  type SavedAnchors,
} from '../src/renderer/history-anchor-rebase'

type Parsed = Awaited<ReturnType<typeof parseDocx>>
type Json = { type?: string; attrs?: Record<string, unknown>; content?: Json[]; text?: string }

const toPm = (p: Parsed) =>
  blocksToPmDoc(p.blocks, readSections(p), pmDocOptions(p as ParsedDocFull))

function para(text: string, jc?: string): string {
  const ppr = jc ? `<w:pPr><w:jc w:val="${jc}"/></w:pPr>` : ''
  return `<w:p>${ppr}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
}

async function open(bodyXml: string): Promise<{ editor: Editor; parsed: Parsed }> {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: toPm(parsed) as never,
  })
  return { editor, parsed }
}

/**
 * The reload half of saveOnce() (file-actions.ts): write the file, parse it
 * again, move the anchors onto it in place and keep the history.
 */
async function save(editor: Editor, parsed: Parsed): Promise<Parsed> {
  const { saveBlocks } = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const reparsed = await parseDocx(await saveDocx(parsed, saveBlocks))
  const next = editor.schema.nodeFromJSON(toPm(reparsed))
  const live = editor.state.doc
  if (!live.eq(next)) {
    expect(rebaseAttrsInPlace(editor, next)).toBe(true)
    const notes = [
      ...reparsed.footnotes.map((n) => `footnote:${n.id}`),
      ...reparsed.endnotes.map((n) => `endnote:${n.id}`),
    ]
    expect(keepHistoryAcrossSave(editor, live, next, notes)).toBe(true)
  }
  return reparsed
}

/** paragraph text and alignment, as the file holds them */
function fileParas(p: Parsed): string[] {
  return p.blocks
    .filter((b) => !b.hidden)
    .map((b) => `${(b.runs ?? []).map((r) => r.text).join('')}|${b.format?.align ?? ''}`)
}

/** paragraph text and alignment, as the editor shows them */
function editorParas(editor: Editor): string[] {
  const out: string[] = []
  editor.state.doc.forEach((n) => out.push(`${n.textContent}|${String(n.attrs.align ?? '')}`))
  return out
}

function paraStart(editor: Editor, index: number): number {
  let pos = 0
  for (let i = 0; i < index; i++) pos += editor.state.doc.child(i).nodeSize
  return pos
}

describe('undo across a save', () => {
  it('undoes typing made before the save', async () => {
    const { editor, parsed } = await open(para('Alpha') + para('Beta'))
    try {
      editor.commands.setTextSelection(6)
      editor.commands.insertContent(' one')
      expect(editor.state.doc.child(0).textContent).toBe('Alpha one')

      const saved = await save(editor, parsed)
      expect(fileParas(saved)[0]).toBe('Alpha one|')

      expect(editor.can().undo()).toBe(true)
      editor.commands.undo()
      expect(editor.state.doc.child(0).textContent).toBe('Alpha')

      // and the file written from the undone state says the same
      const again = await save(editor, saved)
      expect(fileParas(again)).toEqual(editorParas(editor))
    } finally {
      editor.destroy()
    }
  })

  it('brings back a deleted paragraph without taking a neighbour’s formatting', async () => {
    // B (centered) and C (right) move up one anchor once A is gone from the file;
    // A restored with its old anchor would claim B's paragraph bytes
    const { editor, parsed } = await open(
      para('Alpha') + para('Beta', 'center') + para('Gamma', 'right'),
    )
    try {
      const a = editor.state.doc.child(0)
      editor.view.dispatch(editor.state.tr.delete(0, a.nodeSize))
      expect(editorParas(editor)).toEqual(['Beta|center', 'Gamma|right'])

      const saved = await save(editor, parsed)
      expect(fileParas(saved)).toEqual(['Beta|center', 'Gamma|right'])

      editor.commands.undo()
      expect(editorParas(editor).map((p) => p.split('|')[0])).toEqual(['Alpha', 'Beta', 'Gamma'])

      const again = await save(editor, saved)
      expect(fileParas(again)).toEqual(editorParas(editor))
      expect(fileParas(again)).toEqual(['Alpha|', 'Beta|center', 'Gamma|right'])
    } finally {
      editor.destroy()
    }
  })

  it('keeps a section break on its own paragraph after the undo', async () => {
    // Beta ends a landscape section. Alpha restored with its stale anchor would
    // point at Beta's paragraph in the saved file and take its section break.
    const sectBeta =
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' +
      '</w:sectPr></w:pPr><w:r><w:t>Beta</w:t></w:r></w:p>'
    const { editor, parsed } = await open(para('Alpha') + sectBeta + para('Gamma'))
    try {
      editor.view.dispatch(editor.state.tr.delete(0, editor.state.doc.child(0).nodeSize))
      const saved = await save(editor, parsed)
      editor.commands.undo()
      expect(editorParas(editor).map((p) => p.split('|')[0])).toEqual(['Alpha', 'Beta', 'Gamma'])

      const again = await save(editor, saved)
      const xmlOf = (text: string) =>
        again.blocks.find((b) => (b.runs ?? []).map((r) => r.text).join('') === text)
          ?.originalXml ?? ''
      expect(xmlOf('Alpha')).not.toContain('<w:sectPr')
      expect(xmlOf('Beta')).toContain('<w:sectPr')
    } finally {
      editor.destroy()
    }
  })

  it('brings back a footnote reference whose note the save kept', async () => {
    const bytes = new Uint8Array(
      readFileSync(join(__dirname, 'pagination-corpus/docx/06-with-footnotes.docx')),
    )
    const parsed = await parseDocx(bytes)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: toPm(parsed) as never,
    })
    const refs = () => {
      const out: string[] = []
      editor.state.doc.descendants((n) => {
        if (n.type.name === 'docNoteRef') out.push(String(n.attrs.id))
      })
      return out
    }
    try {
      const before = refs()
      const start = editor.state.doc.child(0).nodeSize
      const withNote = editor.state.doc.child(1)
      expect(withNote.textContent.length).toBeGreaterThan(0)
      editor.view.dispatch(editor.state.tr.delete(start, start + withNote.nodeSize))
      expect(refs().length).toBe(before.length - 1)

      const saved = await save(editor, parsed)
      editor.commands.undo()
      expect(refs()).toEqual(before)

      const again = await save(editor, saved)
      const fileRefs: string[] = []
      editor.schema.nodeFromJSON(toPm(again)).descendants((n) => {
        if (n.type.name === 'docNoteRef') fileRefs.push(String(n.attrs.id))
      })
      expect(fileRefs).toEqual(before)
    } finally {
      editor.destroy()
    }
  })

  it('reaches back across two saves and then redoes forward', async () => {
    const { editor, parsed } = await open(para('One') + para('Two') + para('Three'))
    try {
      editor.view.dispatch(editor.state.tr.delete(0, editor.state.doc.child(0).nodeSize))
      const first = await save(editor, parsed)
      const end = paraStart(editor, 2) - 1
      editor.view.dispatch(editor.state.tr.insertText(' more', end))
      const second = await save(editor, first)
      expect(fileParas(second)).toEqual(['Two|', 'Three more|'])

      editor.commands.undo()
      expect(editorParas(editor)).toEqual(['Two|', 'Three|'])
      editor.commands.undo()
      expect(editorParas(editor)).toEqual(['One|', 'Two|', 'Three|'])
      const third = await save(editor, second)
      expect(fileParas(third)).toEqual(['One|', 'Two|', 'Three|'])

      editor.commands.redo()
      editor.commands.redo()
      expect(editorParas(editor)).toEqual(['Two|', 'Three more|'])
      const fourth = await save(editor, third)
      expect(fileParas(fourth)).toEqual(['Two|', 'Three more|'])
    } finally {
      editor.destroy()
    }
  })

  it('starts a new undo step for typing after the save', async () => {
    const { editor, parsed } = await open(para('Alpha') + para('Beta', 'center'))
    try {
      editor.view.dispatch(editor.state.tr.delete(0, editor.state.doc.child(0).nodeSize))
      await save(editor, parsed)
      editor.view.dispatch(editor.state.tr.insertText('X', 1))
      expect(editor.state.doc.child(0).textContent).toBe('XBeta')
      editor.commands.undo()
      // only the typing goes; the paragraph deleted before the save stays deleted
      expect(editorParas(editor)).toEqual(['Beta|center'])
      editor.commands.undo()
      expect(editorParas(editor).map((p) => p.split('|')[0])).toEqual(['Alpha', 'Beta'])
    } finally {
      editor.destroy()
    }
  })
})

/** anchors of a save where nothing survived but the listed blocks */
function anchors(partial: Partial<SavedAnchors> = {}): SavedAnchors {
  return {
    blocks: new Map(),
    tables: new Map(),
    notes: new Map(),
    savedNotes: new Set(),
    links: new Set(),
    images: new Set(),
    ...partial,
  }
}

describe('rebaseHistoryStep', () => {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
  })
  const { schema } = editor

  const replaceWith = (json: Json) =>
    new ReplaceStep(0, 0, new Slice(Fragment.from(schema.nodeFromJSON(json)), 0, 0))
  const attrsOf = (step: ReplaceStep | null) =>
    (step?.slice.content.firstChild?.attrs ?? null) as Record<string, unknown> | null

  it('moves a paragraph anchor onto the saved file', () => {
    const step = replaceWith({
      type: 'docParagraph',
      attrs: { docxIndex: 4 },
      content: [{ type: 'text', text: 'x' }],
    })
    const out = rebaseHistoryStep(step, schema, anchors({ blocks: new Map([[4, 2]]) }))
    expect(attrsOf(out as ReplaceStep)?.docxIndex).toBe(2)
  })

  it('drops the anchor of a paragraph the save left out', () => {
    const step = replaceWith({
      type: 'docParagraph',
      attrs: { docxIndex: 4 },
      content: [{ type: 'text', text: 'x' }],
    })
    const out = rebaseHistoryStep(step, schema, anchors())
    expect(attrsOf(out as ReplaceStep)?.docxIndex).toBeNull()
  })

  it('leaves a step with no anchors as it was', () => {
    const step = replaceWith({ type: 'docParagraph', content: [{ type: 'text', text: 'x' }] })
    expect(rebaseHistoryStep(step, schema, anchors())).toBe(step)
  })

  it('gives a table the signatures of the table the file now holds', () => {
    const step = replaceWith({
      type: 'docTable',
      attrs: { docxIndex: 7, originalStructure: 'old-s', originalFormatting: 'old-f' },
      content: [
        {
          type: 'docTableRow',
          content: [{ type: 'docTableCell', content: [{ type: 'docParagraph' }] }],
        },
      ],
    })
    const kept = rebaseHistoryStep(
      step,
      schema,
      anchors({
        blocks: new Map([[7, 3]]),
        tables: new Map([[3, { originalStructure: 'new-s', originalFormatting: 'new-f' }]]),
      }),
    )
    expect(attrsOf(kept as ReplaceStep)).toMatchObject({
      docxIndex: 3,
      originalStructure: 'new-s',
      originalFormatting: 'new-f',
    })
    // a table the file no longer holds compares against nothing and is rebuilt
    const gone = rebaseHistoryStep(step, schema, anchors())
    expect(attrsOf(gone as ReplaceStep)).toMatchObject({
      docxIndex: null,
      originalStructure: null,
      originalFormatting: null,
    })
  })

  it('refuses an embedded object the saved file no longer holds', () => {
    const step = replaceWith({
      type: 'docProtected',
      attrs: { docxIndex: 5, blockType: 'passthrough', label: 'OLE' },
    })
    expect(rebaseHistoryStep(step, schema, anchors())).toBeNull()
    // still in the file: it comes back from there
    const kept = rebaseHistoryStep(step, schema, anchors({ blocks: new Map([[5, 1]]) }))
    expect(attrsOf(kept as ReplaceStep)?.docxIndex).toBe(1)
  })

  it('lets a picture with its own bytes come back without an anchor', () => {
    const step = replaceWith({
      type: 'docProtected',
      attrs: {
        docxIndex: 5,
        blockType: 'image',
        imageDataUrl: 'data:image/png;base64,iVBORw0KGgo=',
      },
    })
    const out = rebaseHistoryStep(step, schema, anchors())
    expect(out).not.toBeNull()
    expect(attrsOf(out as ReplaceStep)?.docxIndex).toBeNull()
  })

  it('writes an inline picture fresh when the save pruned its relationship', () => {
    const image = {
      type: 'docInlineImage',
      attrs: {
        dataUrl: 'data:image/png;base64,iVBORw0KGgo=',
        widthPx: 10,
        heightPx: 10,
        xml: '<w:drawing><a:blip r:embed="rId9"/></w:drawing>',
      },
    }
    const step = replaceWith({ type: 'docParagraph', content: [image] })
    const imageAttrs = (s: ReplaceStep | null) =>
      s?.slice.content.firstChild?.firstChild?.attrs as Record<string, unknown> | undefined
    const fresh = rebaseHistoryStep(step, schema, anchors())
    expect(imageAttrs(fresh as ReplaceStep)?.xml).toBe('')
    // the same picture with the same relationship is still in the file
    const key = `${image.attrs.dataUrl}\u0000rId9`
    const kept = rebaseHistoryStep(step, schema, anchors({ images: new Set([key]) }))
    expect(kept).toBe(step)
  })

  it('drops a hyperlink relationship id the saved file does not reference', () => {
    const link = schema.marks.link.create({ href: 'https://example.com', rId: 'rId12' })
    const step = new AddMarkStep(1, 2, link)
    const out = rebaseHistoryStep(step, schema, anchors()) as AddMarkStep
    expect(out.mark.attrs.rId).toBeNull()
    expect(out.mark.attrs.href).toBe('https://example.com')
    const kept = rebaseHistoryStep(
      step,
      schema,
      anchors({ links: new Set(['rId12\u0000https://example.com']) }),
    )
    expect(kept).toBe(step)
  })

  it('follows a note reference to its note, and refuses one whose note the file dropped', () => {
    const step = replaceWith({
      type: 'docParagraph',
      content: [{ type: 'docNoteRef', attrs: { kind: 'footnote', id: '3', num: 2 } }],
    })
    const moved = rebaseHistoryStep(
      step,
      schema,
      anchors({ notes: new Map([['footnote:3', '2']]) }),
    ) as ReplaceStep
    expect(moved.slice.content.firstChild?.firstChild?.attrs.id).toBe('2')
    // its reference is gone but the saved file kept the note
    expect(rebaseHistoryStep(step, schema, anchors({ savedNotes: new Set(['footnote:3']) }))).toBe(
      step,
    )
    expect(rebaseHistoryStep(step, schema, anchors())).toBeNull()
  })
})

describe('keepHistoryAcrossSave', () => {
  function withObject(): Editor {
    return new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', attrs: { docxIndex: 0 }, content: [{ type: 'text', text: 'A' }] },
          { type: 'docProtected', attrs: { docxIndex: 1, blockType: 'passthrough', label: 'OLE' } },
          { type: 'docParagraph', attrs: { docxIndex: 2 }, content: [{ type: 'text', text: 'C' }] },
        ],
      } as never,
    })
  }

  /** the live document with its anchors renumbered 0.. as a save would */
  function renumbered(editor: Editor) {
    // getJSON() shares the live nodes' attrs objects: renumber a copy
    const json = JSON.parse(JSON.stringify(editor.getJSON())) as Json
    let i = 0
    for (const n of json.content ?? []) {
      if (n.attrs && 'docxIndex' in n.attrs) n.attrs.docxIndex = i++
    }
    return editor.schema.nodeFromJSON(json)
  }

  it('stops undo before a step that would bring back an object the file lost', () => {
    const editor = withObject()
    try {
      editor.view.dispatch(editor.state.tr.insertText('1', 2))
      // the embedded object goes, as a separate undo step
      const objPos = editor.state.doc.child(0).nodeSize
      const obj = editor.state.doc.child(1)
      const tr = editor.state.tr.delete(objPos, objPos + obj.nodeSize)
      tr.time = Date.now() + 10_000
      editor.view.dispatch(tr)
      expect(editor.can().undo()).toBe(true)
      const live = editor.state.doc
      const next = renumbered(editor)
      expect(rebaseAttrsInPlace(editor, next)).toBe(true)
      expect(keepHistoryAcrossSave(editor, live, next)).toBe(true)
      // the typing is older than the object's removal, so it goes too
      expect(editor.can().undo()).toBe(false)
    } finally {
      editor.destroy()
    }
  })

  it('keeps the newer edits when only an older step cannot come back', () => {
    const editor = withObject()
    try {
      const objPos = editor.state.doc.child(0).nodeSize
      const obj = editor.state.doc.child(1)
      editor.view.dispatch(editor.state.tr.delete(objPos, objPos + obj.nodeSize))
      // a later, separate edit
      const tr = editor.state.tr.insertText('!', editor.state.doc.content.size - 1)
      tr.time = Date.now() + 10_000
      editor.view.dispatch(tr)
      const live = editor.state.doc
      const next = renumbered(editor)
      expect(rebaseAttrsInPlace(editor, next)).toBe(true)
      expect(keepHistoryAcrossSave(editor, live, next)).toBe(true)
      expect(editor.state.doc.lastChild?.textContent).toBe('C!')
      editor.commands.undo()
      expect(editor.state.doc.lastChild?.textContent).toBe('C')
      expect(editor.state.doc.childCount).toBe(2)
      expect(editor.can().undo()).toBe(false)
    } finally {
      editor.destroy()
    }
  })

  it('pairs anchors only between documents of the same shape', () => {
    const editor = withObject()
    try {
      const other = editor.schema.nodeFromJSON({
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'A' }] }],
      })
      expect(savedAnchors(editor.state.doc, other)).toBeNull()
      expect(keepHistoryAcrossSave(editor, editor.state.doc, other)).toBe(false)
    } finally {
      editor.destroy()
    }
  })
})

describe('saveOnce wiring', () => {
  const src = readFileSync(join(__dirname, '../src/renderer/file-actions.ts'), 'utf8')

  it('keeps the history after an in-place rebase and resets it only as a fallback', () => {
    const saveOnce = src.indexOf('async function saveOnce(')
    const rebase = src.indexOf('rebasedInPlace = rebaseAttrsInPlace(editor, rebuilt)', saveOnce)
    const keep = src.indexOf(
      '!keepHistoryAcrossSave(editor, liveBeforeRebase, rebuilt!, savedNotes, docAttrs)',
      saveOnce,
    )
    expect(rebase).toBeGreaterThan(saveOnce)
    expect(keep).toBeGreaterThan(rebase)
    // the live document is captured before the rebase changes it
    const capture = src.indexOf('const liveBeforeRebase = editor.state.doc', saveOnce)
    expect(capture).toBeGreaterThan(saveOnce)
    expect(capture).toBeLessThan(rebase)
    expect(src).not.toContain('if (rebasedInPlace) resetEditorHistory(editor)')
  })
})
