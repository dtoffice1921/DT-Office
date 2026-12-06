/**
 * Regression tests for the 3 Docs textbox UX fixes:
 *  1. Dragging textboxes (inserted, floating, side-wrapped, rotated, border-drag, editing mode)
 *     updates textboxes[0].offsetXEmu/YEmu so the box actually moves and persists on save.
 *  2. Selection/edit frame & move/resize handles live on .box-rotator / .doc-textbox itself
 *     rather than on the detached anchor-line .doc-protected wrapper.
 *  3. Width/height resizing (east/west/south/corner handles, rotated resize, side-wrap sync,
 *     border-box CSS, and Shape Format Size inputs) works accurately and persists.
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx, type TextboxDisplay } from '@dtoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { insertTextboxAt } from '../src/renderer/components/ribbon-tabs'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setFloatingWrap } from '../src/renderer/editor/floating-z-order'
import { ribbonProps } from './helpers/ribbon-props'

const EMU_PER_PX = 9525

const CSS = readFileSync(
  join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
  'utf8',
)

const FLOATING_TEXTBOX_XML =
  '<w:p><w:r><w:t>Anchor paragraph</w:t></w:r></w:p>' +
  '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice Requires="wps"><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>952500</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>476250</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1905000" cy="952500"/>' +
  '<wp:wrapNone/>' +
  '<wp:docPr id="101" name="TextBox 101"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:cNvSpPr txBox="1"/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>' +
  '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>' +
  '<wps:bodyPr/>' +
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Floating box</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
  '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
  '<mc:Fallback/></mc:AlternateContent></w:r></w:p>'

async function openDoc(bodyXml = '<w:p><w:r><w:t>Body</w:t></w:r></w:p>') {
  const source = await buildDocx({ bodyXml })
  const parsed = await parseDocx(source)
  const container = document.createElement('div')
  document.body.appendChild(container)
  const editor = new Editor({
    element: container,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return {
    editor,
    parsed,
    cleanup: () => {
      editor.destroy()
      container.remove()
    },
  }
}

function firstTextboxPos(editor: Editor): number {
  let pos = -1
  editor.state.doc.descendants((node, p) => {
    if (pos === -1 && node.type.name === 'docProtected' && Array.isArray(node.attrs.textboxes)) {
      pos = p
    }
    return pos === -1
  })
  return pos
}

function boxOf(editor: Editor, pos: number): TextboxDisplay {
  return (editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[])[0]
}

function dragElement(target: EventTarget, x1: number, y1: number, x2: number, y2: number): void {
  target.dispatchEvent(
    new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: x1, clientY: y1 }),
  )
  window.dispatchEvent(new MouseEvent('mousemove', { clientX: x2, clientY: y2 }))
  window.dispatchEvent(new MouseEvent('mouseup', { clientX: x2, clientY: y2 }))
}

describe('textbox dragging', () => {
  it('moves a floating rectangular textbox (from .docx) and updates both textboxes[0] and DOM', async () => {
    const { editor, parsed, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    expect(boxOf(editor, pos).floating).toBe(true)
    expect(boxOf(editor, pos).offsetXEmu).toBe(100 * EMU_PER_PX)
    expect(boxOf(editor, pos).offsetYEmu).toBe(50 * EMU_PER_PX)

    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const handle = wrapper.querySelector('.box-rotator > .doc-move-handle') as HTMLElement
    expect(handle).not.toBeNull()

    dragElement(handle, 10, 10, 50, 40) // dx=+40, dy=+30
    const moved = boxOf(editor, pos)
    expect(moved.offsetXEmu).toBe(140 * EMU_PER_PX)
    expect(moved.offsetYEmu).toBe(80 * EMU_PER_PX)

    const updatedWrapper = editor.view.nodeDOM(pos) as HTMLElement
    const rotator = updatedWrapper.querySelector('.box-rotator') as HTMLElement
    expect(rotator.style.left).toContain('140.0px')
    expect(rotator.style.top).toBe('80px')

    // Save & reparse keeps the new coordinates
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const savedBox = reparsed.blocks.find((b) => b.textboxes)?.textboxes?.[0]
    expect(savedBox?.offsetXEmu).toBe(140 * EMU_PER_PX)
    expect(savedBox?.offsetYEmu).toBe(80 * EMU_PER_PX)
    cleanup()
  })

  it('newly inserted Simple Text Box starts floating and can be dragged even while in editing mode', async () => {
    const { editor, cleanup } = await openDoc()
    const pos = insertTextboxAt(editor)!
    expect(pos).toBeGreaterThan(-1)
    expect(boxOf(editor, pos).floating).toBe(true)

    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const textbox = wrapper.querySelector('.doc-textbox') as HTMLElement
    // Enter text-editing mode as focusTextboxEditorAt does
    textbox.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, button: 0 }))
    expect(wrapper.classList.contains('doc-content-editing')).toBe(true)

    const handle = wrapper.querySelector('.box-rotator > .doc-move-handle') as HTMLElement
    dragElement(handle, 20, 20, 80, 65) // dx=+60, dy=+45
    expect(wrapper.classList.contains('doc-content-editing')).toBe(false)
    expect(boxOf(editor, pos).offsetXEmu).toBe(60 * EMU_PER_PX)
    expect(boxOf(editor, pos).offsetYEmu).toBe(45 * EMU_PER_PX)
    cleanup()
  })

  it('allows dragging a plain rectangular textbox directly by its outer border ring', async () => {
    const { editor, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const boxEl = wrapper.querySelector('.doc-textbox') as HTMLElement
    // Mock laid-out rect (100..300 x 100..200)
    boxEl.getBoundingClientRect = () => new DOMRect(100, 100, 200, 100)

    // Press at (102, 150) — 2px inside left border
    dragElement(boxEl, 102, 150, 132, 170) // dx=+30, dy=+20
    expect(boxOf(editor, pos).offsetXEmu).toBe(130 * EMU_PER_PX)
    expect(boxOf(editor, pos).offsetYEmu).toBe(70 * EMU_PER_PX)
    cleanup()
  })

  it('drags a side-wrapped (Square) textbox cleanly without snapping back and preserves square wrap on save', async () => {
    const { editor, parsed, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
    setFloatingWrap(editor, 'square-left')
    expect(boxOf(editor, pos).wrapSide).toBe('left')

    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const handle = wrapper.querySelector('.box-rotator > .doc-move-handle') as HTMLElement
    dragElement(handle, 10, 10, 70, 50) // dx=+60, dy=+40

    const moved = boxOf(editor, pos)
    expect(moved.floating).toBe(true)
    expect(moved.wrapSide).toBeUndefined()
    expect(moved.wrapSides).toBe(true)
    expect(moved.offsetXEmu).toBe(160 * EMU_PER_PX)
    expect(moved.offsetYEmu).toBe(90 * EMU_PER_PX)

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const savedXml = (plan.saveBlocks.find((b) => b.kind === 'xml') as { xml: string }).xml
    expect(savedXml).toContain('<wp:wrapSquare')
    expect(reparsed.blocks.find((b) => b.textboxes)?.textboxes?.[0].offsetXEmu).toBe(
      160 * EMU_PER_PX,
    )
    cleanup()
  })
})

describe('textbox selection/edit frame & handles placement', () => {
  it('mounts move, edge-resize, corner-resize, and rotate handles inside .box-rotator', async () => {
    const { editor, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const rotator = wrapper.querySelector(':scope > .box-rotator') as HTMLElement
    expect(rotator).not.toBeNull()
    expect(wrapper.querySelector(':scope > .doc-move-handle')).toBeNull()
    expect(rotator.querySelector(':scope > .doc-move-handle')).not.toBeNull()
    expect(rotator.querySelector(':scope > .box-resize-edge-w')).not.toBeNull()
    expect(rotator.querySelector(':scope > .box-resize-edge-e')).not.toBeNull()
    expect(rotator.querySelector(':scope > .box-resize-edge-s')).not.toBeNull()
    expect(rotator.querySelector(':scope > .box-resize-handle')).not.toBeNull()
    expect(rotator.querySelector(':scope > .box-rotate-handle')).not.toBeNull()
    cleanup()
  })

  it('CSS uses border-box on .doc-textbox and keeps edit/selection frame on .doc-textbox rather than wrapper', () => {
    expect(CSS).toMatch(/\.doc-textbox\s*\{[^}]*box-sizing:\s*border-box/)
    expect(CSS).toContain(
      '.doc-protected-textboxes:has(> .box-rotator, > .doc-textbox-side > .box-rotator)',
    )
    expect(CSS).toContain('.doc-protected.doc-content-editing > .box-rotator > .doc-move-handle')
    expect(CSS).toContain(
      '.doc-protected-textboxes.doc-content-editing > .box-rotator > .box-resize-edge',
    )
  })
})

describe('textbox width & height resizing', () => {
  it('east edge handle adjusts widthPx only and persists across save/reparse', async () => {
    const { editor, parsed, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    const initial = boxOf(editor, pos)
    expect(initial.widthPx).toBe(200)
    expect(initial.heightPx).toBe(100)

    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const eHandle = wrapper.querySelector('.box-resize-edge-e') as HTMLElement
    dragElement(eHandle, 200, 150, 275, 190) // +75px X, +40px Y ignored

    const resized = boxOf(editor, pos)
    expect(resized.widthPx).toBe(275)
    expect(resized.heightPx).toBe(100)
    const boxEl = wrapper.querySelector('.doc-textbox') as HTMLElement
    expect(boxEl.style.width).toBe('275px')

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const saved = reparsed.blocks.find((b) => b.textboxes)?.textboxes?.[0]
    expect(saved?.widthPx).toBe(275)
    expect(saved?.heightPx).toBe(100)
    cleanup()
  })

  it('west edge handle adjusts widthPx and shifts offsetXEmu to keep the right edge anchored', async () => {
    const { editor, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const wHandle = wrapper.querySelector('.box-resize-edge-w') as HTMLElement

    // Drag west edge left by 30px -> width increases 200 -> 230, offsetX shifts 100 -> 70
    dragElement(wHandle, 100, 150, 70, 150)
    const resized = boxOf(editor, pos)
    expect(resized.widthPx).toBe(230)
    expect(resized.offsetXEmu).toBe(70 * EMU_PER_PX)
    cleanup()
  })

  it('corner resize handle accounts for box rotation angle', async () => {
    const { editor, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    const node = editor.state.doc.nodeAt(pos)!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        textboxes: [{ ...boxOf(editor, pos), rotDeg: 90 }],
      }),
    )

    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const seHandle = wrapper.querySelector('.box-resize-handle') as HTMLElement
    // Rotated 90° CW: screen +Y corresponds to local +X (width), screen -X to local +Y (height)
    dragElement(seHandle, 150, 150, 130, 190) // dxScreen=-20, dyScreen=+40 -> local dx=+40, dy=+20
    const resized = boxOf(editor, pos)
    expect(resized.widthPx).toBe(240)
    expect(resized.heightPx).toBe(120)
    cleanup()
  })

  it('Shape Format ribbon exposes Width/Height Size inputs and updates widthPx', async () => {
    const { editor, cleanup } = await openDoc(FLOATING_TEXTBOX_XML)
    const pos = firstTextboxPos(editor)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))

    const fs = computeFormatState(editor)
    expect(fs.textboxSelected).toBe(true)
    expect(fs.shapeWidthPx).toBe(200)
    expect(fs.shapeHeightPx).toBe(100)

    const ribbonHost = document.createElement('div')
    document.body.appendChild(ribbonHost)
    const root = createRoot(ribbonHost)
    act(() => {
      root.render(createElement(Ribbon, ribbonProps(editor, fs)))
    })
    const inputs = ribbonHost.querySelectorAll<HTMLInputElement>('.table-size-inputs input')
    expect(inputs.length).toBe(2) // Height and Width
    const widthInput = inputs[1]!
    act(() => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
      setter.call(widthInput, '10 cm')
      widthInput.dispatchEvent(new Event('input', { bubbles: true }))
      widthInput.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    // 10 cm ≈ 378 px (10 * 567 twips = 5670 twips = 378 px)
    expect(boxOf(editor, pos).widthPx).toBe(378)

    act(() => root.unmount())
    ribbonHost.remove()
    cleanup()
  })
})
