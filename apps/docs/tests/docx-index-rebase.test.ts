import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { parseDocx, readSections, saveDocx } from '@dtoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  blocksToPmDoc,
  pmDocOptions,
  pmDocToSavePlan,
  type PmNode,
} from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { rebaseAttrsInPlace, rebasePatches } from '../src/renderer/docx-index-rebase'

type Json = { type?: string; attrs?: Record<string, unknown>; content?: Json[]; text?: string }

async function openFixture(): Promise<{ editor: Editor; json: Json }> {
  const bytes = new Uint8Array(
    readFileSync(join(__dirname, 'pagination-corpus/docx/fixture-simple.docx')),
  )
  const parsed = await parseDocx(bytes)
  const json = blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)) as Json
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: json as never,
  })
  return { editor, json }
}

/** the same document with every docxIndex moved by `shift` */
function shifted(json: Json, shift: number): Json {
  const copy = JSON.parse(JSON.stringify(json)) as Json
  const visit = (n: Json): void => {
    if (n.attrs && typeof n.attrs.docxIndex === 'number') n.attrs.docxIndex += shift
    n.content?.forEach(visit)
  }
  visit(copy)
  return copy
}

describe('rebaseAttrsInPlace', () => {
  it('moves only the docxIndex anchors and leaves the content untouched', async () => {
    const { editor, json } = await openFixture()
    try {
      const next = editor.schema.nodeFromJSON(shifted(json, 3))
      expect(editor.state.doc.eq(next)).toBe(false)
      const before = editor.state.doc
      const firstChild = before.child(0)

      expect(rebaseAttrsInPlace(editor, next)).toBe(true)

      expect(editor.state.doc.eq(next)).toBe(true)
      // text nodes and content are the same objects: nothing was rebuilt
      expect(editor.state.doc.textContent).toBe(before.textContent)
      expect(editor.state.doc.child(0).content.eq(firstChild.content)).toBe(true)
    } finally {
      editor.destroy()
    }
  })

  it('keeps the caret where it was', async () => {
    const { editor, json } = await openFixture()
    try {
      editor.commands.setTextSelection(3)
      const next = editor.schema.nodeFromJSON(shifted(json, 2))
      expect(rebaseAttrsInPlace(editor, next)).toBe(true)
      expect(editor.state.selection.from).toBe(3)
    } finally {
      editor.destroy()
    }
  })

  it('does not record the rebase as an undoable edit', async () => {
    const { editor, json } = await openFixture()
    try {
      const next = editor.schema.nodeFromJSON(shifted(json, 1))
      expect(rebaseAttrsInPlace(editor, next)).toBe(true)
      expect(editor.can().undo()).toBe(false)
    } finally {
      editor.destroy()
    }
  })

  it('also rebases another attribute the file normalized on an edited block', async () => {
    const { editor, json } = await openFixture()
    try {
      const changed = shifted(json, 1)
      const para = changed.content!.find((n) => n.type === 'docParagraph')!
      para.attrs!.spaceBefore = 120
      const next = editor.schema.nodeFromJSON(changed)
      expect(rebaseAttrsInPlace(editor, next)).toBe(true)
      expect(editor.state.doc.eq(next)).toBe(true)
    } finally {
      editor.destroy()
    }
  })

  it('refuses when the text differs, leaving the editor untouched', async () => {
    const { editor, json } = await openFixture()
    try {
      const changed = shifted(json, 1)
      const firstText = (function find(n: Json): Json | undefined {
        if (n.type === 'text') return n
        for (const c of n.content ?? []) {
          const hit = find(c)
          if (hit) return hit
        }
        return undefined
      })(changed)
      expect(firstText).toBeDefined()
      firstText!.text = `${firstText!.text ?? ''}!`
      const before = editor.state.doc
      expect(rebaseAttrsInPlace(editor, editor.schema.nodeFromJSON(changed))).toBe(false)
      expect(editor.state.doc).toBe(before)
    } finally {
      editor.destroy()
    }
  })

  it('refuses when a block was added', async () => {
    const { editor, json } = await openFixture()
    try {
      const more = shifted(json, 0)
      more.content = [...(more.content ?? []), JSON.parse(JSON.stringify(more.content?.[0]))]
      const next = editor.schema.nodeFromJSON(more)
      expect(rebasePatches(editor.state.doc, next)).toBeNull()
    } finally {
      editor.destroy()
    }
  })

  it('keeps the formatting picked at the caret', async () => {
    const { editor, json } = await openFixture()
    try {
      const picked = editor.schema.marks.docTextStyle.create({ color: 'FF0000' })
      editor.view.dispatch(editor.state.tr.setStoredMarks([picked]))
      const next = editor.schema.nodeFromJSON(shifted(json, 1))
      expect(rebaseAttrsInPlace(editor, next)).toBe(true)
      expect(editor.state.storedMarks?.some((m) => m.eq(picked))).toBe(true)
    } finally {
      editor.destroy()
    }
  })

  it.each<[string, (e: Editor) => boolean]>([
    ['font color', (e) => e.commands.setMark('docTextStyle', { color: 'FF0000' })],
    ['highlight', (e) => e.commands.setMark('docTextStyle', { highlight: 'yellow' })],
    ['font size', (e) => e.commands.setMark('docTextStyle', { sizeHalfPoints: 40 })],
    ['bold', (e) => e.commands.toggleMark('bold')],
    ['underline', (e) => e.commands.toggleMark('underline')],
  ])('rebases a saved %s change in place', async (_name, format) => {
    const bytes = await buildDocx({
      bodyXml:
        '<w:p><w:r><w:rPr><w:b w:val="0"/><w:color w:val="111827"/></w:rPr>' +
        '<w:t>Formatted words</w:t></w:r></w:p>' +
        '<w:p><w:r><w:t>Untouched</w:t></w:r></w:p>',
    })
    const parsed = await parseDocx(bytes)
    const toPm = (p: typeof parsed) => blocksToPmDoc(p.blocks, readSections(p), pmDocOptions(p))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: toPm(parsed) as never,
    })
    try {
      const from = 4
      // inside one run, so the save has to split it
      editor.commands.setTextSelection({ from, to: from + 3 })
      expect(format(editor)).toBe(true)
      const { saveBlocks } = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const reparsed = await parseDocx(await saveDocx(parsed, saveBlocks))
      const next = editor.schema.nodeFromJSON(toPm(reparsed))
      expect(editor.state.doc.eq(next)).toBe(false)

      expect(rebaseAttrsInPlace(editor, next)).toBe(true)

      expect(editor.state.doc.eq(next)).toBe(true)
      expect(editor.state.selection.from).toBe(from)
      expect(editor.state.selection.to).toBe(from + 3)
    } finally {
      editor.destroy()
    }
  })
})
