import { describe, expect, it } from 'vitest'
import { getSchema } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { optimizeSchemaMemory } from '../src/renderer/editor/schema-memory'

describe('optimizeSchemaMemory', () => {
  it('interns identical immutable docTextStyle marks while preserving equality and JSON round-trip', () => {
    const schema = getSchema(editorExtensions)
    optimizeSchemaMemory(schema)

    const m1 = schema.marks.docTextStyle.create({ font: 'Times New Roman', sizeHalfPoints: 26 })
    const m2 = schema.marks.docTextStyle.create({ font: 'Times New Roman', sizeHalfPoints: 26 })
    const m3 = schema.marks.docTextStyle.create({ font: 'Arial', sizeHalfPoints: 24 })

    expect(m1).toBe(m2)
    expect(m1.eq(m2)).toBe(true)
    expect(m1).not.toBe(m3)
    expect(m1.eq(m3)).toBe(false)
    expect(m1.attrs.font).toBe('Times New Roman')
    expect(m1.attrs.sizeHalfPoints).toBe(26)
    expect(m1.attrs.color).toBeNull()
    expect(m1.toJSON().attrs.font).toBe('Times New Roman')
  })

  it('produces fast-mode fixed-shape attrs on docParagraph with all defaults intact', () => {
    const schema = getSchema(editorExtensions)
    optimizeSchemaMemory(schema)

    const p1 = schema.nodes.docParagraph.create({ docxIndex: 1, align: 'center' })
    const p2 = schema.nodes.docParagraph.create({ docxIndex: 1, align: 'center' })
    const p3 = schema.nodes.docParagraph.create({ docxIndex: 2, align: 'left' })

    expect(p1.sameMarkup(p2)).toBe(true)
    expect(p1.sameMarkup(p3)).toBe(false)
    expect(p1.attrs.docxIndex).toBe(1)
    expect(p1.attrs.align).toBe('center')
    expect(p1.attrs.styleId).toBeNull()
    expect(p1.attrs.aiChanged).toBe(false)
    expect(Object.getPrototypeOf(p1.attrs)).toBe(Object.prototype)
  })
})
