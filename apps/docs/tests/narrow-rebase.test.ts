import { describe, expect, it } from 'vitest'
import { Schema, type Node as PmNode } from '@tiptap/pm/model'
import { EditorState, TextSelection } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { narrowRebase } from '../src/renderer/editor/narrow-rebase'

const schema = new Schema({
  nodes: {
    doc: { content: 'block+' },
    paragraph: {
      content: 'text*',
      group: 'block',
      attrs: { docxIndex: { default: null } },
      toDOM: () => ['p', 0],
    },
    cell: {
      content: 'paragraph+',
      attrs: { docxIndex: { default: null } },
      toDOM: () => ['td', 0],
    },
    table: { content: 'cell+', group: 'block', toDOM: () => ['table', 0] },
    text: {},
  },
  marks: { strong: { toDOM: () => ['strong', 0] } },
})

const p = (text: string, docxIndex: number | null) =>
  schema.node('paragraph', { docxIndex }, text ? schema.text(text) : [])

/** A live document with two unsaved paragraphs inserted at `at`, and the saved reload of it. */
function liveAndSaved(n: number, at: number): { live: PmNode; saved: PmNode } {
  const live: PmNode[] = []
  const saved: PmNode[] = []
  for (let i = 0; i < n; i++) {
    if (i === at) {
      live.push(p('new one', null), p('new two', null))
      saved.push(p('new one', i), p('new two', i + 1))
    }
    live.push(p(`block ${i}`, i))
    saved.push(p(`block ${i}`, i >= at ? i + 2 : i))
  }
  return { live: schema.node('doc', null, live), saved: schema.node('doc', null, saved) }
}

describe('narrowRebase', () => {
  it('returns null for equal documents', () => {
    const { saved } = liveAndSaved(10, 4)
    const state = EditorState.create({ doc: saved })
    expect(narrowRebase(state, saved)).toBeNull()
  })

  it('updates shifted anchors with attribute steps that move no position', () => {
    const { live, saved } = liveAndSaved(60, 20)
    const caret = live.content.size - 30
    const state = EditorState.create({
      doc: live,
      selection: TextSelection.create(live, caret),
    })
    const tr = narrowRebase(state, saved)!
    expect(tr).toBeTruthy()
    expect(tr.doc.eq(saved)).toBe(true)
    expect(tr.mapping.map(caret)).toBe(caret)
    expect(tr.selection.from).toBe(caret)
    // page-gap widgets survive: nothing they sit on was replaced
    const widgets = []
    for (let i = 0, pos = 0; i < live.childCount; pos += live.child(i).nodeSize, i++)
      if (i % 7 === 0) widgets.push(Decoration.widget(pos, () => document.createElement('span')))
    const set = DecorationSet.create(live, widgets)
    expect(set.map(tr.mapping, tr.doc).find().length).toBe(widgets.length)
  })

  it('replaces only a block whose text differs', () => {
    const blocks = Array.from({ length: 20 }, (_, i) => p(`block ${i}`, i))
    const live = schema.node('doc', null, blocks)
    const savedBlocks = blocks.slice()
    savedBlocks[5] = schema.node(
      'paragraph',
      { docxIndex: 5 },
      schema.text('block 5', [schema.mark('strong')]),
    )
    const saved = schema.node('doc', null, savedBlocks)
    const tr = narrowRebase(EditorState.create({ doc: live }), saved)!
    expect(tr.doc.eq(saved)).toBe(true)
    expect(tr.steps.length).toBe(1)
  })

  it('reconciles anchors inside table cells', () => {
    const cell = (text: string, idx: number) =>
      schema.node('cell', { docxIndex: idx }, [p(text, idx)])
    const live = schema.node('doc', null, [
      p('a', 0),
      schema.node('table', null, [cell('x', 1), cell('y', 2)]),
    ])
    const saved = schema.node('doc', null, [
      p('a', 0),
      schema.node('table', null, [cell('x', 3), cell('y', 4)]),
    ])
    const tr = narrowRebase(EditorState.create({ doc: live }), saved)!
    expect(tr.doc.eq(saved)).toBe(true)
    expect(tr.mapping.map(5)).toBe(5)
  })

  it('swaps a differing middle when the block count changes', () => {
    const live = schema.node('doc', null, [p('a', 0), p('b', 1), p('c', 2)])
    const saved = schema.node('doc', null, [
      p('a', 0),
      schema.node('table', null, [schema.node('cell', null, [p('t', 1)])]),
      p('c', 2),
    ])
    const tr = narrowRebase(EditorState.create({ doc: live }), saved)!
    expect(tr.doc.eq(saved)).toBe(true)
  })
})
