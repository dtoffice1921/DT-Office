import { Editor, Node } from '@tiptap/core'
import { afterEach, describe, expect, it } from 'vitest'
import { keepNodeViewsOnMount } from '../src/renderer/editor/keep-node-views'
import { skipManualScrollAnchor } from '../src/renderer/editor/pm-scroll-anchor'

const Doc = Node.create({ name: 'doc', topNode: true, content: 'block+' })
const Text = Node.create({ name: 'text', group: 'inline' })
const Para = Node.create({
  name: 'paragraph',
  group: 'block',
  content: 'inline*',
  parseHTML: () => [{ tag: 'p' }],
  renderHTML: () => ['p', 0],
})

// a block with a plain (non-React) node view, like the app's own
const Boxed = Node.create({
  name: 'boxed',
  group: 'block',
  content: 'inline*',
  parseHTML: () => [{ tag: 'div[data-boxed]' }],
  renderHTML: () => ['div', { 'data-boxed': '' }, 0],
  addNodeView: () => () => {
    const dom = document.createElement('div')
    dom.dataset.boxed = ''
    return { dom, contentDOM: dom }
  },
})

let editor: Editor | null = null
afterEach(() => {
  editor?.destroy()
  editor = null
})

function make(): Editor {
  editor = new Editor({
    extensions: [Doc, Text, Para, Boxed],
    content: '<p>one</p><div data-boxed>two</div><p>three</p>',
  })
  return editor
}

describe('keepNodeViewsOnMount', () => {
  it('keeps the node views a mount would re-send, so the document is not redrawn', () => {
    const ed = make()
    const before = ed.view.props.nodeViews
    const firstPara = ed.view.dom.firstElementChild
    keepNodeViewsOnMount(ed)
    ed.createNodeViews()
    expect(ed.view.props.nodeViews).toBe(before)
    expect(ed.view.dom.firstElementChild).toBe(firstPara)
  })

  it('still sets node views on a view that has none', () => {
    const ed = make()
    ed.view.setProps({ nodeViews: {} })
    keepNodeViewsOnMount(ed)
    ed.createNodeViews()
    expect(Object.keys(ed.view.props.nodeViews ?? {})).toContain('boxed')
  })
})

describe('skipManualScrollAnchor', () => {
  it('marks an engine without CSS scroll anchoring so ProseMirror skips its own', () => {
    const dom = document.createElement('div')
    const style = dom.style as CSSStyleDeclaration & { overflowAnchor?: string }
    if (style.overflowAnchor != null) return // engine has native anchoring
    skipManualScrollAnchor(dom)
    expect(style.overflowAnchor).not.toBeUndefined()
    expect(dom.getAttribute('style') ?? '').toBe('')
  })
})
