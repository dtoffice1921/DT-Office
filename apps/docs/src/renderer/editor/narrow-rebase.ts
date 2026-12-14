/**
 * Rebase the editor onto the document a save just wrote, touching as little
 * as possible.
 *
 * After a save the editor reloads from the saved bytes so docxIndex anchors
 * point at the new file. Replacing the whole document (setContent) drops every
 * page-gap decoration, so the page re-flows without page breaks until the next
 * pagination pass puts them back. Chromium's scroll anchoring hides that; the
 * WebKit web view of the Lite build has no scroll anchoring, so the text
 * visibly jumps and the view lands a page or two above the caret.
 *
 * Most of what a save changes is node attributes (the anchors of every block
 * after an inserted paragraph shift). Those go in as attribute steps, which
 * move no position: decorations, selection and scroll stay where they are.
 * Only a node whose structure or text differs is replaced, on its own.
 */
import { Mark, type Node as PmNode } from '@tiptap/pm/model'
import { Selection, type EditorState, type Transaction } from '@tiptap/pm/state'

/** Same type, marks and child count: the two nodes can be reconciled by attributes and children. */
function sameShape(a: PmNode, b: PmNode): boolean {
  if (a.type !== b.type || !Mark.sameSet(a.marks, b.marks)) return false
  if (a.isText || b.isText) return a.text === b.text
  return a.childCount === b.childCount
}

/** Attribute names whose values differ between two nodes of the same type. */
function changedAttrs(a: PmNode, b: PmNode): string[] {
  const keys = new Set([...Object.keys(a.attrs), ...Object.keys(b.attrs)])
  const out: string[] = []
  for (const key of keys) {
    if (JSON.stringify(a.attrs[key]) !== JSON.stringify(b.attrs[key])) out.push(key)
  }
  return out
}

/**
 * Bring node `a` (at `pos` in the original document) to `b` inside `tr`.
 * `pos` is mapped through the steps added so far.
 */
function reconcile(tr: Transaction, a: PmNode, b: PmNode, pos: number): void {
  if (a.eq(b)) return
  const at = tr.mapping.map(pos)
  if (!sameShape(a, b) || a.isText) {
    tr.replaceWith(at, tr.mapping.map(pos + a.nodeSize, -1), b)
    return
  }
  for (const key of changedAttrs(a, b)) tr.setNodeAttribute(at, key, b.attrs[key])
  let childPos = pos + 1
  for (let i = 0; i < a.childCount; i++) {
    const ca = a.child(i)
    reconcile(tr, ca, b.child(i), childPos)
    childPos += ca.nodeSize
  }
}

/** Top-level blocks equal or reconcilable at the head and the tail. */
function commonEnds(cur: PmNode, next: PmNode): { head: number; tail: number } {
  const n = Math.min(cur.childCount, next.childCount)
  let head = 0
  while (head < n && sameShape(cur.child(head), next.child(head))) head++
  let tail = 0
  while (
    tail < n - head &&
    sameShape(cur.child(cur.childCount - 1 - tail), next.child(next.childCount - 1 - tail))
  )
    tail++
  return { head, tail }
}

/**
 * A transaction that turns `state.doc` into `next` with attribute steps and
 * node-sized replacements; `null` when both documents are already equal;
 * `undefined` when it cannot reproduce `next` exactly (the caller then
 * replaces the whole document as before).
 */
export function narrowRebase(state: EditorState, next: PmNode): Transaction | null | undefined {
  const cur = state.doc
  if (cur.eq(next)) return null
  if (cur.type !== next.type) return undefined
  try {
    const tr = state.tr
    for (const key of changedAttrs(cur, next)) tr.setDocAttribute(key, next.attrs[key])
    const { head, tail } = commonEnds(cur, next)
    let pos = 0
    for (let i = 0; i < head; i++) {
      reconcile(tr, cur.child(i), next.child(i), pos)
      pos += cur.child(i).nodeSize
    }
    // blocks between the reconcilable head and tail are swapped as one range
    const midEndA = cur.childCount - tail
    const midEndB = next.childCount - tail
    if (head < midEndA || head < midEndB) {
      let endPos = pos
      for (let i = head; i < midEndA; i++) endPos += cur.child(i).nodeSize
      const blocks: PmNode[] = []
      for (let i = head; i < midEndB; i++) blocks.push(next.child(i))
      tr.replaceWith(tr.mapping.map(pos), tr.mapping.map(endPos, -1), blocks)
      pos = endPos
    }
    for (let i = midEndA, j = midEndB; i < cur.childCount; i++, j++) {
      reconcile(tr, cur.child(i), next.child(j), pos)
      pos += cur.child(i).nodeSize
    }
    if (!tr.doc.eq(next)) return undefined
    // same size: the caret keeps its exact position even where its block was swapped
    if (tr.doc.content.size === cur.content.size) {
      try {
        tr.setSelection(Selection.fromJSON(tr.doc, state.selection.toJSON()))
      } catch {
        /* the mapped selection stays */
      }
    }
    return tr
  } catch {
    return undefined
  }
}
