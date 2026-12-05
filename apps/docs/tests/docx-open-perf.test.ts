import { describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import type { Block } from '@genoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { planByElement, type PlanProps } from '../src/renderer/pagination-plan'
import { findAnyTocRegion, hasDocumentToc } from '../src/renderer/ai/ai-toc'

const EMPTY_PLAN_PROPS: PlanProps = {
  paraEffective: () => undefined,
  additiveSpacing: false,
  autoSpacingPt: 14,
  showDeleted: false,
}

describe('DOCX open performance optimizations', () => {
  it('planByElement resolves top-level block elements in O(N) without calling view.nodeDOM', () => {
    const content = Array.from({ length: 120 }, (_, i) => ({
      type: 'docParagraph',
      content: [{ type: 'text', text: `Paragraph ${i}` }],
    }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content },
    })

    const spy = vi.spyOn(editor.view, 'nodeDOM')
    const planOf = planByElement(editor.state.doc, editor.view, EMPTY_PLAN_PROPS)

    expect(spy).not.toHaveBeenCalled()
    const firstEl = editor.view.dom.firstElementChild as HTMLElement
    expect(firstEl).toBeTruthy()
    expect(planOf(firstEl)?.pos).toBe(0)
    const lastEl = editor.view.dom.lastElementChild as HTMLElement
    expect(planOf(lastEl)?.pos).toBeGreaterThan(0)
    expect(planOf(lastEl)?.node).toBe(editor.state.doc.lastChild)

    spy.mockRestore()
    editor.destroy()
  })

  it('findAnyTocRegion skips non-protected blocks and scales linearly with large docs', () => {
    const count = 1500
    const content = Array.from({ length: count }, (_, i) => ({
      type: 'docParagraph',
      attrs: { docxIndex: i },
      content: [{ type: 'text', text: `Body line ${i}` }],
    }))
    const blocks: Block[] = Array.from({ length: count }, (_, i) => ({
      id: `b-${i}`,
      type: 'paragraph',
      docxIndex: i,
      text: `Body line ${i}`,
      runs: [{ text: `Body line ${i}` }],
      originalXml: `<w:p><w:r><w:t>Body line ${i}</w:t></w:r></w:p>`,
    }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content },
    })

    const t0 = performance.now()
    expect(findAnyTocRegion(editor.state.doc, blocks)).toBeNull()
    expect(hasDocumentToc(editor.state.doc, blocks)).toBe(false)
    const elapsed = performance.now() - t0
    expect(elapsed).toBeLessThan(200)

    editor.destroy()
  })

  it('caches DropCap and SDT decorations across selection changes without losing chrome', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { dropCap: 'drop:3' },
            content: [{ type: 'text', text: 'Once upon a time' }],
          },
          {
            type: 'docParagraph',
            attrs: { sdtShell: JSON.stringify({ alias: 'Summary', group: 1 }) },
            content: [{ type: 'text', text: 'Control part 1' }],
          },
          {
            type: 'docParagraph',
            attrs: { sdtShell: JSON.stringify({ alias: 'Summary', group: 1 }) },
            content: [{ type: 'text', text: 'Control part 2' }],
          },
        ],
      },
    })

    // DropCap decoration renders immediately from plugin state
    expect(editor.view.dom.querySelector('.has-drop-cap')).not.toBeNull()

    // Focusing inside the grouped SDT lights up both member paragraphs
    editor.view.dom.dispatchEvent(new FocusEvent('focus'))
    const secondParaStart = editor.state.doc.child(0).nodeSize + 1
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, secondParaStart)),
    )
    const sdtNodes = editor.view.dom.querySelectorAll('.has-sdt')
    expect(sdtNodes).toHaveLength(2)
    expect(sdtNodes[0].getAttribute('data-sdt-alias')).toBe('Summary')

    // Moving cursor outside the SDT clears the chrome
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 2)))
    expect(editor.view.dom.querySelectorAll('.has-sdt')).toHaveLength(0)

    editor.destroy()
  })
})
