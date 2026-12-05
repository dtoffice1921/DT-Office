import { Extension } from '@tiptap/core'
import { Mark, type MarkType, type NodeType, type Schema } from '@tiptap/pm/model'

/**
 * ProseMirror's default `computeAttrs` builds every node/mark `attrs` object
 * via `Object.create(null)` and inserts all declared attribute keys (50+ on
 * `docParagraph` and 45+ on `docTextStyle`). In V8, `Object.create(null)`
 * always uses slow dictionary mode (`NameDictionary`), consuming ~1.5 KB per
 * paragraph and ~780 B per textStyle mark (~55 MB on a 9,000-block document).
 *
 * This module applies two semantics-preserving optimizations per Schema:
 * 1. Fast-mode fixed-shape `computeAttrs` on high-cardinality NodeTypes:
 *    returns a plain `{}` object with every schema attribute key populated in
 *    the exact same order so V8 assigns a single shared Hidden Class (~6x
 *    smaller than a dictionary hash table, with identical `for..in`, `Object.keys`,
 *    `sameMarkup`, `toJSON`, and `validate` behavior).
 * 2. Bounded interning of immutable `docTextStyle` `Mark` instances: collapses
 *    tens of thousands of identical run-formatting marks into shared immutable
 *    instances (and makes `Mark.eq` hit the `this === other` fast path).
 */

interface InternalAttrSpec {
  hasDefault: boolean
  default: unknown
  validate?: (value: unknown) => void
}

interface InternalNodeType extends NodeType {
  attrs: Record<string, InternalAttrSpec>
  defaultAttrs: Record<string, unknown> | null
  computeAttrs(attrs: Record<string, unknown> | null): Record<string, unknown>
}

interface InternalMarkType extends MarkType {
  attrs: Record<string, InternalAttrSpec>
  instance: Mark | null
}

const FAST_ATTR_NODE_TYPES = [
  'docParagraph',
  'docHeading',
  'docListItem',
  'docTableCell',
  'docTableHeader',
  'docTableRow',
  'docTable',
  'docProtected',
  'docInlineImage',
] as const

const MAX_INTERNED_MARKS = 4096

const optimizedSchemas = new WeakSet<Schema>()

/** Build a fast-mode fixed-shape attribute object matching ProseMirror's computeAttrs. */
function makeFastComputeAttrs(
  attrSpecs: Record<string, InternalAttrSpec>,
): (value: Record<string, unknown> | null) => Record<string, unknown> {
  const entries = Object.entries(attrSpecs)
  // Pre-build a template prototype-free-value key list; assigning keys in a
  // constant order onto `{}` keeps V8 in fast-properties mode with one shared Map.
  return (value: Record<string, unknown> | null): Record<string, unknown> => {
    const built: Record<string, unknown> = {}
    for (let i = 0; i < entries.length; i++) {
      const [name, attr] = entries[i]
      let given = value ? value[name] : undefined
      if (given === undefined) {
        if (attr.hasDefault) {
          given = attr.default
        } else {
          throw new RangeError(`No value supplied for attribute ${name}`)
        }
      } else if (attr.validate) {
        attr.validate(given)
      }
      built[name] = given
    }
    return built
  }
}

function internMarkKey(
  entries: ReadonlyArray<[string, InternalAttrSpec]>,
  attrs: Record<string, unknown>,
): string | null {
  let key = ''
  for (let i = 0; i < entries.length; i++) {
    const name = entries[i][0]
    const v = attrs[name]
    if (v === null || v === undefined) continue
    if (typeof v === 'string') {
      key += `${i}:s:${v.length}:${v}\0`
    } else if (typeof v === 'number' || typeof v === 'boolean') {
      key += `${i}:${typeof v === 'number' ? 'n' : 'b'}:${String(v)}\0`
    } else {
      // Non-primitive attr value (rare): skip interning to avoid mutability/key collisions.
      return null
    }
  }
  return key
}

export function optimizeSchemaMemory(schema: Schema): void {
  if (!schema || optimizedSchemas.has(schema)) return
  optimizedSchemas.add(schema)

  for (const name of FAST_ATTR_NODE_TYPES) {
    const nodeType = schema.nodes[name] as InternalNodeType | undefined
    if (!nodeType || !nodeType.attrs) continue
    const fastBuild = makeFastComputeAttrs(nodeType.attrs)
    const defaultAttrs = nodeType.defaultAttrs ? fastBuild(null) : null
    if (defaultAttrs) nodeType.defaultAttrs = defaultAttrs
    nodeType.computeAttrs = (attrs: Record<string, unknown> | null) => {
      if (!attrs && defaultAttrs) return defaultAttrs
      return fastBuild(attrs)
    }
  }

  const textStyle = schema.marks.docTextStyle as InternalMarkType | undefined
  if (textStyle && textStyle.attrs) {
    const entries = Object.entries(textStyle.attrs)
    const fastBuild = makeFastComputeAttrs(textStyle.attrs)
    const cache = new Map<string, Mark>()
    textStyle.create = (attrs: Record<string, unknown> | null = null): Mark => {
      if (!attrs && textStyle.instance) return textStyle.instance
      const built = fastBuild(attrs)
      const key = internMarkKey(entries, built)
      if (key !== null) {
        const hit = cache.get(key)
        if (hit) return hit
      }
      const mark = new (Mark as unknown as new (
        type: MarkType,
        attrs: Record<string, unknown>,
      ) => Mark)(textStyle, built)
      if (key !== null) {
        if (cache.size >= MAX_INTERNED_MARKS) {
          // Evict oldest entry (Map preserves insertion order) to keep memory bounded.
          const oldest = cache.keys().next()
          if (!oldest.done) cache.delete(oldest.value)
        }
        cache.set(key, mark)
      }
      return mark
    }
  }
}

export const SchemaMemoryExtension = Extension.create({
  name: 'schemaMemory',
  onBeforeCreate() {
    optimizeSchemaMemory(this.editor.schema)
  },
})
