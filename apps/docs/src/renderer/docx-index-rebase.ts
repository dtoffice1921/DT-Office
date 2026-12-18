import type { Editor } from '@tiptap/core'
import { Mark, type Node as ProseNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { TRACK_IGNORE } from './editor/revisions'

/** one node attribute that must move to the rebuilt document's value */
export interface AttrPatch {
  pos: number
  name: string
  value: unknown
}

/** one inline range whose marks must move to the rebuilt document's set */
export interface MarkPatch {
  from: number
  to: number
  live: readonly Mark[]
  next: readonly Mark[]
}

export interface RebasePatches {
  attrs: AttrPatch[]
  marks: MarkPatch[]
}

/**
 * After a save the file is parsed again and every block's `docxIndex` anchor
 * points into the NEW file. Inserting or deleting a block shifts those
 * anchors, and the file can also normalize an attribute of an edited block.
 * Formatting text changes its marks too: they carry the run's raw rPr, which
 * the save regenerates. So the rebuilt document may differ from the live one
 * by attributes and marks alone.
 *
 * Returns each difference with its position and new value, or null as soon as
 * the two documents differ in structure or text. The caller then falls back to
 * replacing the whole document.
 */
export function rebasePatches(live: ProseNode, next: ProseNode): RebasePatches | null {
  const attrs: AttrPatch[] = []
  const marks: MarkPatch[] = []

  const walkNode = (a: ProseNode, b: ProseNode, pos: number): boolean => {
    if (a.type !== b.type) return false
    for (const name of Object.keys(b.attrs)) {
      if (JSON.stringify(a.attrs[name]) !== JSON.stringify(b.attrs[name])) {
        attrs.push({ pos, name, value: b.attrs[name] })
      }
    }
    // content of a non-leaf node starts one position after its opening token
    return walkContent(a, b, pos + 1)
  }

  // Text nodes split wherever the marks change, so the two sides may cut the
  // same text at different places: walk text by overlapping range, not by node.
  const walkContent = (a: ProseNode, b: ProseNode, start: number): boolean => {
    let i = 0
    let j = 0
    let usedA = 0
    let usedB = 0
    let pos = start
    while (i < a.childCount && j < b.childCount) {
      const x = a.child(i)
      const y = b.child(j)
      if (x.isText !== y.isText) return false
      const size = x.isText ? Math.min(x.nodeSize - usedA, y.nodeSize - usedB) : x.nodeSize
      if (x.isText) {
        if (x.text!.slice(usedA, usedA + size) !== y.text!.slice(usedB, usedB + size)) return false
      } else if (!walkNode(x, y, pos)) return false
      if (!Mark.sameSet(x.marks, y.marks)) {
        marks.push({ from: pos, to: pos + size, live: x.marks, next: y.marks })
      }
      pos += size
      usedA += size
      usedB += size
      if (!x.isText || usedA === x.nodeSize) {
        i++
        usedA = 0
      }
      if (!y.isText || usedB === y.nodeSize) {
        j++
        usedB = 0
      }
    }
    return i === a.childCount && j === b.childCount
  }

  // the document node itself has no opening token: its children start at 0
  if (live.type !== next.type || !walkContent(live, next, 0)) return null
  return { attrs, marks }
}

function applyPatches(tr: Transaction, patches: RebasePatches): void {
  // neither attribute nor mark steps move positions, so every recorded
  // position stays valid
  for (const { pos, name, value } of patches.attrs) tr.setNodeAttribute(pos, name, value)
  for (const { from, to, live, next } of patches.marks) {
    for (const mark of live) if (!mark.isInSet(next)) tr.removeMark(from, to, mark)
    for (const mark of next) if (!mark.isInSet(live)) tr.addMark(from, to, mark)
  }
}

/**
 * Moves the live document's attributes and marks onto the rebuilt document's
 * values without replacing the content, so the view keeps its scroll position,
 * caret and per-block layout decorations (a replacement rebuilds all of them,
 * which for a multi-section document shows as text spilling past the margin
 * and the page jumping until the next pagination pass).
 *
 * Returns false, with the editor untouched, when the documents differ in
 * structure or text, or when the patches do not reproduce `next` exactly.
 */
export function rebaseAttrsInPlace(editor: Editor, next: ProseNode): boolean {
  const { state } = editor
  const patches = rebasePatches(state.doc, next)
  if (!patches) return false
  if (patches.attrs.length === 0 && patches.marks.length === 0) return true
  const tr = state.tr
  applyPatches(tr, patches)
  // content only: the live document's own attributes hold undo state (hfHistory,
  // sectionHistory) that no file carries
  if (!tr.doc.content.eq(next.content)) return false
  // steps clear the stored marks: a font picked at the caret must outlive the save
  if (state.storedMarks) tr.setStoredMarks(state.storedMarks)
  tr.setMeta('addToHistory', false)
  tr.setMeta(TRACK_IGNORE, true)
  editor.view.dispatch(tr)
  return true
}
