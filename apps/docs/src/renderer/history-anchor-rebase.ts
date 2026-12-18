import type { Editor } from '@tiptap/core'
import type { Node as ProseNode, Schema } from '@tiptap/pm/model'
import { Plugin, type EditorState } from '@tiptap/pm/state'
import { Step } from '@tiptap/pm/transform'
import { parsePersistableDataUrl } from './editor/clipboard-roundtrip'
import { TRACK_IGNORE } from './editor/revisions'
import type { DocAttrRebaser } from './history-doc-attrs'

/**
 * Undo across a save.
 *
 * A save parses the written file again and moves every block's `docxIndex`
 * anchor onto the new file (docx-index-rebase.ts). The undo history still holds
 * content from before the save: its anchors point into the OLD file, and the
 * next save would copy the wrong block's bytes for a block brought back by
 * undo. The history used to be dropped at every save for that reason, so
 * Cmd+Z stopped at the save point.
 *
 * Instead, the anchors inside the history are moved onto the new file the same
 * way the live document's were:
 * - a block that is still in the file gets its new `docxIndex` (and a table its
 *   new structure/formatting signatures, which say what the file holds);
 * - a block that the save left out gets no anchor, so it saves as new content,
 *   exactly like a block pasted from another document;
 * - a picture or hyperlink whose relationship the save may have pruned drops
 *   its relationship id and is written fresh from its own data;
 * - a note reference follows its note's new id, or keeps its id when the
 *   saved file still holds the note;
 * - a header/footer or page-setup edit is restated over the new file
 *   (history-doc-attrs.ts).
 *
 * Content that cannot stand on its own once its anchor is gone (an embedded
 * object such as a chart part or OLE object, a note the file no longer holds,
 * a picture with no bytes of its own) cannot come back safely. The history is
 * then kept only for the edits newer than the oldest step that would bring such
 * content back: undo stops there, as it did at every save before.
 */

/** where each pre-save anchor lives in the saved file */
export interface SavedAnchors {
  /** old docxIndex → new docxIndex, or null when the block is not in the file */
  blocks: Map<number, number | null>
  /** new docxIndex → the table signatures the saved file holds */
  tables: Map<number, { originalStructure: unknown; originalFormatting: unknown }>
  /** `${kind}:${old id}` → new note id */
  notes: Map<string, string>
  /** `${kind}:${id}` of every note the saved file holds, referenced or not */
  savedNotes: Set<string>
  /** `${rId}\0${href}` of every hyperlink the saved document references */
  links: Set<string>
  /** `${dataUrl}\0${rIds}` of every inline picture the saved document references */
  images: Set<string>
}

const REL_REF_RE = /\br:(?:embed|id|link|pict|dm|lo|qs|cs)="([^"]*)"/g

function relIdsOf(xml: string): string {
  return [...xml.matchAll(REL_REF_RE)]
    .map((m) => m[1])
    .sort()
    .join(',')
}

function imageKey(attrs: Record<string, unknown>): string {
  return `${String(attrs.dataUrl ?? '')}\u0000${relIdsOf(String(attrs.xml ?? ''))}`
}

function linkKey(attrs: Record<string, unknown>): string {
  return `${String(attrs.rId ?? '')}\u0000${String(attrs.href ?? '')}`
}

function noteKey(attrs: Record<string, unknown>): string {
  return `${String(attrs.kind ?? 'footnote')}:${String(attrs.id ?? '')}`
}

/**
 * Pairs the live document as it was before the post-save rebase with the
 * document rebuilt from the saved file. The two must have the same structure
 * (rebaseAttrsInPlace only runs when they do); returns null otherwise.
 */
export function savedAnchors(
  live: ProseNode,
  next: ProseNode,
  savedNotes: Iterable<string> = [],
): SavedAnchors | null {
  const a: ProseNode[] = []
  const b: ProseNode[] = []
  live.descendants((n) => {
    if (!n.isText) a.push(n)
  })
  next.descendants((n) => {
    if (!n.isText) b.push(n)
  })
  if (a.length !== b.length) return null

  const anchors: SavedAnchors = {
    blocks: new Map(),
    tables: new Map(),
    notes: new Map(),
    savedNotes: new Set(savedNotes),
    links: new Set(),
    images: new Set(),
  }
  for (let i = 0; i < a.length; i++) {
    const x = a[i]!
    const y = b[i]!
    if (x.type !== y.type) return null
    const oldIdx = x.attrs.docxIndex as unknown
    const newIdx = y.attrs.docxIndex as unknown
    // the first holder of an anchor owns it, as in the save plan (convert.ts)
    if (typeof oldIdx === 'number' && !anchors.blocks.has(oldIdx)) {
      anchors.blocks.set(oldIdx, typeof newIdx === 'number' ? newIdx : null)
    }
    if (y.type.name === 'docTable' && typeof newIdx === 'number') {
      anchors.tables.set(newIdx, {
        originalStructure: y.attrs.originalStructure,
        originalFormatting: y.attrs.originalFormatting,
      })
    }
    if (y.type.name === 'docNoteRef') anchors.notes.set(noteKey(x.attrs), String(y.attrs.id ?? ''))
  }
  next.descendants((n) => {
    if (n.type.name === 'docInlineImage' && n.attrs.xml) anchors.images.add(imageKey(n.attrs))
    for (const m of n.marks) {
      if (m.type.name === 'link' && m.attrs.rId) anchors.links.add(linkKey(m.attrs))
    }
  })
  return anchors
}

type Json = Record<string, unknown>

/** a block whose bytes the save plan can write without its source anchor */
function standsAlone(attrs: Json): boolean {
  if (attrs.genXml || attrs.genImage || attrs.genChart) return true
  return (
    attrs.blockType === 'image' &&
    typeof attrs.imageDataUrl === 'string' &&
    parsePersistableDataUrl(attrs.imageDataUrl) !== null
  )
}

class StepRebaser {
  changed = false
  unrestorable = false

  constructor(
    private readonly anchors: SavedAnchors,
    private readonly docAttrs?: DocAttrRebaser,
  ) {}

  private set(attrs: Json, name: string, value: unknown): void {
    if (JSON.stringify(attrs[name] ?? null) === JSON.stringify(value ?? null)) return
    attrs[name] = value
    this.changed = true
  }

  mark(json: Json | undefined): void {
    if (!json || json.type !== 'link') return
    const attrs = json.attrs as Json | undefined
    if (!attrs?.rId) return
    // a dropped relationship id is allocated again from the href at save
    if (!this.anchors.links.has(linkKey(attrs))) this.set(attrs, 'rId', null)
  }

  node(json: Json | undefined): void {
    if (!json) return
    const type = json.type as string
    const attrs = json.attrs as Json | undefined
    if (attrs) {
      if (typeof attrs.docxIndex === 'number') {
        const next = this.anchors.blocks.get(attrs.docxIndex) ?? null
        this.set(attrs, 'docxIndex', next)
        if (type === 'docTable') {
          const sig = next === null ? undefined : this.anchors.tables.get(next)
          this.set(attrs, 'originalStructure', sig?.originalStructure ?? null)
          this.set(attrs, 'originalFormatting', sig?.originalFormatting ?? null)
        }
        if (type === 'docProtected' && next === null && !standsAlone(attrs)) {
          this.unrestorable = true
        }
      }
      if (type === 'docNoteRef') {
        // a note whose reference is still in the document follows it; one the
        // save kept unreferenced keeps its id; one the file dropped is gone
        const key = noteKey(attrs)
        const id = this.anchors.notes.get(key)
        if (id !== undefined) this.set(attrs, 'id', id)
        else if (!this.anchors.savedNotes.has(key)) this.unrestorable = true
      }
      if (type === 'docInlineImage' && typeof attrs.xml === 'string' && relIdsOf(attrs.xml)) {
        if (!this.anchors.images.has(imageKey(attrs))) {
          // same bargain as a cross-document paste: fresh drawing bytes from
          // the picture's own data (convert.ts newPictureXml)
          if (parsePersistableDataUrl(String(attrs.dataUrl ?? ''))) this.set(attrs, 'xml', '')
          else this.unrestorable = true
        }
      }
    }
    for (const m of (json.marks as Json[] | undefined) ?? []) this.mark(m)
    for (const c of (json.content as Json[] | undefined) ?? []) this.node(c)
  }

  step(json: Json): void {
    switch (json.stepType) {
      case 'replace':
      case 'replaceAround': {
        const slice = json.slice as Json | undefined
        for (const c of (slice?.content as Json[] | undefined) ?? []) this.node(c)
        return
      }
      case 'addMark':
      case 'removeMark':
      case 'addNodeMark':
      case 'removeNodeMark':
        this.mark(json.mark as Json | undefined)
        return
      case 'attr':
        if (json.attr === 'docxIndex' && typeof json.value === 'number') {
          const next = this.anchors.blocks.get(json.value) ?? null
          if (next !== json.value) {
            json.value = next
            this.changed = true
          }
        }
        return
      case 'docAttr': {
        if (!this.docAttrs) return
        const next = this.docAttrs.rebase(json.attr as string, json.value)
        if (next === undefined) this.unrestorable = true
        else this.set(json, 'value', next)
        return
      }
      default:
        return
    }
  }
}

/** the step with its anchors moved onto the saved file; null when it cannot come back */
export function rebaseHistoryStep(
  step: Step,
  schema: Schema,
  anchors: SavedAnchors,
  docAttrs?: DocAttrRebaser,
): Step | null {
  // toJSON() shares the live nodes' attrs objects: rewrite a copy, never them
  const json = JSON.parse(JSON.stringify(step.toJSON())) as Json
  const rebaser = new StepRebaser(anchors, docAttrs)
  rebaser.step(json)
  if (rebaser.unrestorable) return null
  if (!rebaser.changed) return step
  return Step.fromJSON(schema, json)
}

/* prosemirror-history keeps its classes private; these are the shapes it uses */
interface HistItem {
  map: unknown
  step?: Step
  selection?: unknown
  mirrorOffset?: number
}
interface HistItems {
  length: number
  forEach(f: (item: HistItem, i: number) => void): void
  append(items: HistItem[]): HistItems
}
interface HistBranch {
  items: HistItems
  eventCount: number
}
interface HistState {
  done: HistBranch
  undone: HistBranch
}
type BranchCtor = (new (items: HistItems, eventCount: number) => HistBranch) & {
  empty: HistBranch
}
type ItemCtor = new (map: unknown, step?: Step, selection?: unknown, mirror?: number) => HistItem

function rebaseBranch(
  branch: HistBranch,
  schema: Schema,
  anchors: SavedAnchors,
  docAttrs?: DocAttrRebaser,
): HistBranch {
  const Branch = branch.constructor as BranchCtor
  const items: HistItem[] = []
  branch.items.forEach((item) => {
    items.push(item)
  })
  if (items.length === 0) return branch
  const Item = items[0]!.constructor as ItemCtor
  let cut = -1
  const rebased = items.map((item, i) => {
    if (!item.step) return item
    const step = rebaseHistoryStep(item.step, schema, anchors, docAttrs)
    if (step === null) {
      cut = i
      return item
    }
    return step === item.step ? item : new Item(item.map, step, item.selection, item.mirrorOffset)
  })
  // Items run oldest → newest and an event starts at its item carrying a
  // selection: keep only the events that begin after the last unrestorable step.
  let kept = rebased
  if (cut >= 0) {
    const start = rebased.findIndex((item, i) => i > cut && item.selection)
    kept = start < 0 ? [] : rebased.slice(start)
  }
  const events = kept.filter((item) => item.step && item.selection).length
  if (events === 0) return Branch.empty
  return new Branch(Branch.empty.items.append(kept), events)
}

function historyPlugin(state: EditorState): Plugin | undefined {
  return state.plugins.find((p) =>
    String((p as unknown as { key: string }).key).startsWith('history$'),
  )
}

/**
 * Keeps the undo/redo history after a save whose reload only moved anchors
 * (rebaseAttrsInPlace), with every anchor inside it moved onto the saved file.
 *
 * `live` is the document as it was right before the rebase, `next` the one
 * rebuilt from the saved file, `savedNotes` the `${kind}:${id}` of the notes
 * the saved file holds, `docAttrs` restates the header/footer and page-setup
 * steps. Returns false, with nothing changed, when the
 * two cannot be paired; the caller then drops the history as before.
 */
export function keepHistoryAcrossSave(
  editor: Editor,
  live: ProseNode,
  next: ProseNode,
  savedNotes: Iterable<string> = [],
  docAttrs?: DocAttrRebaser,
): boolean {
  const plugin = historyPlugin(editor.state)
  if (!plugin) return true
  const anchors = savedAnchors(live, next, savedNotes)
  if (!anchors) return false
  const hist = plugin.getState(editor.state) as HistState | undefined
  if (!hist?.done || !hist.undone) return false
  let rebased: HistState
  try {
    const HistoryState = hist.constructor as new (
      done: HistBranch,
      undone: HistBranch,
      prevRanges: null,
      prevTime: number,
      prevComposition: number,
    ) => HistState
    // prevTime 0 starts a new undo group: typing after the save never merges
    // into the edit made before it
    rebased = new HistoryState(
      rebaseBranch(hist.done, editor.schema, anchors, docAttrs),
      rebaseBranch(hist.undone, editor.schema, anchors, docAttrs),
      null,
      0,
      -1,
    )
  } catch {
    return false
  }
  const spec = plugin.spec as Plugin['spec'] & { state: NonNullable<Plugin['spec']['state']> }
  const replacement = new Plugin({ ...spec, state: { ...spec.state, init: () => rebased } })
  editor.unregisterPlugin('history')
  editor.registerPlugin(replacement)
  // undoing the first of these steps records the live value for redo
  const tr = editor.state.tr
  for (const [attr, value] of Object.entries(docAttrs?.saved ?? {})) {
    if (tr.doc.attrs[attr] != null) tr.setDocAttribute(attr, value)
  }
  if (tr.docChanged) {
    editor.view.dispatch(tr.setMeta('addToHistory', false).setMeta(TRACK_IGNORE, true))
  }
  return true
}
