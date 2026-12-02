import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  BUILTIN_EQUATIONS,
  EquationModal,
  MATHTYPE_TOOLBAR_CATEGORIES,
  insertEquationFromLatex,
  insertInlineEquationFromLatex,
} from '../src/renderer/components/EquationModal'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { equationBlockJson, inlineEquationNodeJson } from '../src/renderer/editor/equation'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { ribbonProps } from './helpers/ribbon-props'

async function openDoc(): Promise<{
  editor: Editor
  parsed: Awaited<ReturnType<typeof parseDocx>>
}> {
  const source = await buildDocx({ bodyXml: '<w:p><w:r><w:t>hello</w:t></w:r></w:p>' })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { editor, parsed }
}

describe('equation insertion', () => {
  it('inserts a display equation that renders native MathML in the editor', async () => {
    const { editor } = await openDoc()
    insertEquationFromLatex(editor, 'x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}')

    const host = editor.view.dom.querySelector('.doc-formula-math')
    expect(host).not.toBeNull()
    expect(host!.innerHTML).toContain('<mfrac>')
    expect(host!.innerHTML).toContain('<msqrt>')
    // the editable token strip exists alongside as the edit-mode fallback
    expect(editor.view.dom.querySelectorAll('.doc-formula-token').length).toBeGreaterThan(0)
    editor.destroy()
  })

  it('saves the inserted equation and reparses it as a formula block', async () => {
    const { editor, parsed } = await openDoc()
    insertEquationFromLatex(editor, 'a^2 + b^2 = c^2')

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const bytes = await saveDocx(parsed, plan.saveBlocks)
    const reparsed = await parseDocx(bytes)

    const formulaBlock = reparsed.blocks.find((b) => b.formulaDisplay)
    expect(formulaBlock).toBeDefined()
    expect(formulaBlock!.formulaDisplay!.mathml).toContain('<msup>')
    expect(formulaBlock!.formulaDisplay!.tokens.join('')).toContain('=')
    editor.destroy()
  })

  it('every builtin gallery equation converts without error', async () => {
    const { editor } = await openDoc()
    for (const eq of BUILTIN_EQUATIONS) {
      expect(() => insertEquationFromLatex(editor, eq.latex), eq.name).not.toThrow()
    }
    expect(editor.view.dom.querySelectorAll('.doc-formula-math').length).toBe(
      BUILTIN_EQUATIONS.length,
    )
    editor.destroy()
  })

  it('every MathType toolbar item across all 5 categories compiles to valid m:oMath XML', () => {
    expect(MATHTYPE_TOOLBAR_CATEGORIES.map((c) => c.id)).toEqual([
      'structures',
      'calculus',
      'matrices',
      'greek',
      'symbols',
    ])
    for (const category of MATHTYPE_TOOLBAR_CATEGORIES) {
      for (const item of category.items) {
        const sampleLatex = item.latex.replace(/#0/g, 'x').replace(/#\?/g, 'n')
        const block = equationBlockJson(sampleLatex)
        expect(String(block.attrs?.genXml), `${category.id}: ${item.title}`).toContain('<m:oMath>')
      }
    }
  })

  it('normalizes MathLive dialect macros and exports standard m:oMath on .docx save', async () => {
    const { editor, parsed } = await openDoc()
    insertEquationFromLatex(
      editor,
      '\\int_{0}^{\\infty} \\mleft( \\frac{\\exponentialE^{-x^2}}{\\sqrt[3]{x + \\placeholder{1}}} \\mright) \\differentialD x',
    )

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const bytes = await saveDocx(parsed, plan.saveBlocks)
    const reparsed = await parseDocx(bytes)

    const formulaBlock = reparsed.blocks.find((b) => b.formulaDisplay)
    expect(formulaBlock).toBeDefined()
    expect(formulaBlock!.formulaDisplay!.omml).toContain('<m:oMath>')
    expect(formulaBlock!.formulaDisplay!.omml).toContain('<m:nary>')
    expect(formulaBlock!.formulaDisplay!.omml).toContain('<m:rad>')
    editor.destroy()
  })

  it('dispatches ai-docs-edit-inline-math on double-click for both block and inline formulas and updates in place', async () => {
    const { editor, parsed } = await openDoc()
    insertEquationFromLatex(editor, '\\frac{a}{b}')
    insertInlineEquationFromLatex(editor, '\\alpha + \\beta')

    const events: Array<{ pos: number; latex: string; kind: 'inline' | 'block' }> = []
    const listener = (e: Event) => {
      events.push((e as CustomEvent).detail)
    }
    window.addEventListener('ai-docs-edit-inline-math', listener)

    try {
      const blockMath = editor.view.dom.querySelector('.doc-formula-math') as HTMLElement
      expect(blockMath).not.toBeNull()
      blockMath.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))

      const inlineMath = editor.view.dom.querySelector('.doc-inline-math') as HTMLElement
      expect(inlineMath).not.toBeNull()
      inlineMath.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))

      expect(events).toHaveLength(2)
      expect(events[0]).toMatchObject({ kind: 'block', latex: '\\frac{a}{b}' })
      expect(events[1]).toMatchObject({ kind: 'inline', latex: '\\alpha + \\beta' })

      // Simulate clicking "Cập nhật" in EquationModal for the block formula
      const blockTarget = events[0]!
      const blockNode = editor.state.doc.nodeAt(blockTarget.pos)!
      const nextBlock = editor.schema.nodeFromJSON(equationBlockJson('\\sum_{i=1}^{n} x_i^2'))
      editor.view.dispatch(
        editor.state.tr.replaceWith(
          blockTarget.pos,
          blockTarget.pos + blockNode.nodeSize,
          nextBlock,
        ),
      )

      // Simulate clicking "Cập nhật" in EquationModal for the inline formula
      const inlineTarget = events[1]!
      const nextInline = inlineEquationNodeJson('\\sqrt[n]{x}')
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(inlineTarget.pos, undefined, nextInline.attrs),
      )

      // Verify updated .docx export contains valid m:oMath for both updated formulas
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const bytes = await saveDocx(parsed, plan.saveBlocks)
      const reparsed = await parseDocx(bytes)
      const savedBlockFormula = reparsed.blocks.find((b) => b.formulaDisplay)
      expect(savedBlockFormula?.formulaDisplay?.omml).toContain('<m:nary>')
      const savedInlineRun = reparsed.blocks.flatMap((b) => b.runs ?? []).find((r) => r.math)
      expect(savedInlineRun?.math?.omml).toContain('<m:rad>')
    } finally {
      window.removeEventListener('ai-docs-edit-inline-math', listener)
      editor.destroy()
    }
  })

  it('triggers ai-docs-open-equation-modal when pressing Ctrl+M, Cmd+M, or Cmd+Alt+M in the editor', async () => {
    const { editor } = await openDoc()
    let openCount = 0
    const onOpen = () => {
      openCount++
    }
    window.addEventListener('ai-docs-open-equation-modal', onOpen)

    try {
      // Ctrl + M
      editor.view.dom.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'm',
          code: 'KeyM',
          ctrlKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
      expect(openCount).toBe(1)

      // Cmd + M (macOS)
      editor.view.dom.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'm',
          code: 'KeyM',
          metaKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
      expect(openCount).toBe(2)

      // Cmd + Alt + M (macOS, where Option+M may emit 'µ' for e.key while e.code is 'KeyM')
      editor.view.dom.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'µ',
          code: 'KeyM',
          metaKey: true,
          altKey: true,
          bubbles: true,
          cancelable: true,
        }),
      )
      expect(openCount).toBe(3)
    } finally {
      window.removeEventListener('ai-docs-open-equation-modal', onOpen)
      editor.destroy()
    }
  })

  it('renders MathType button on the Ribbon and opens the MathLive EquationModal on click', async () => {
    const { editor } = await openDoc()
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)

    try {
      act(() => {
        root.render(createElement(Ribbon, ribbonProps(editor, computeFormatState(editor))))
      })

      const mathTypeBtn = container.querySelector<HTMLButtonElement>(
        '[data-testid="ribbon-mathtype-btn"]',
      )
      expect(mathTypeBtn).not.toBeNull()
      expect(mathTypeBtn!.textContent).toContain('MathType')

      act(() => {
        mathTypeBtn!.click()
      })

      const modal = container.querySelector('.dt-mathlive-modal')
      expect(modal).not.toBeNull()
    } finally {
      act(() => root.unmount())
      container.remove()
      editor.destroy()
    }
  })

  it('inserts equation at the saved cursor position and supports atomic Undo/Redo', async () => {
    const { editor } = await openDoc()
    // Move cursor to position 3 (between "he" and "llo")
    editor.commands.setTextSelection(3)
    expect(editor.state.selection.from).toBe(3)

    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    let closed = false

    try {
      act(() => {
        root.render(
          createElement(EquationModal, {
            editor,
            onClose: () => {
              closed = true
            },
          }),
        )
      })

      // Check inline toggle and insert a formula via the MathType palette button
      const inlineCheckbox = container.querySelector<HTMLInputElement>(
        '.equation-inline-toggle input[type="checkbox"]',
      )
      expect(inlineCheckbox).not.toBeNull()
      act(() => {
        inlineCheckbox!.click()
      })

      // Click the Square Root button in the MathType palette and type 'x'
      const sqrtBtn = [...container.querySelectorAll<HTMLButtonElement>('.dt-mathtype-btn')].find(
        (b) => b.textContent === '√x',
      )
      expect(sqrtBtn).toBeDefined()
      act(() => {
        sqrtBtn!.click()
      })

      // Click the primary Insert button
      const insertBtn = container.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')
      expect(insertBtn).not.toBeNull()
      expect(insertBtn!.disabled).toBe(false)
      act(() => {
        insertBtn!.click()
      })

      expect(closed).toBe(true)
      const inlineMath = editor.view.dom.querySelector('.doc-inline-math')
      expect(inlineMath).not.toBeNull()

      // Single Undo step removes the inserted equation and restores original text
      expect(editor.can().undo()).toBe(true)
      act(() => {
        editor.commands.undo()
      })
      expect(editor.view.dom.querySelector('.doc-inline-math')).toBeNull()
      expect(editor.state.doc.textContent).toBe('hello')

      // Single Redo step restores the inserted equation
      expect(editor.can().redo()).toBe(true)
      act(() => {
        editor.commands.redo()
      })
      expect(editor.view.dom.querySelector('.doc-inline-math')).not.toBeNull()
    } finally {
      act(() => root.unmount())
      container.remove()
      editor.destroy()
    }
  })

  it('preserves MathLive focus on tab/host mousedown and exposes user-select: text CSS rules', async () => {
    const { editor } = await openDoc()
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)

    try {
      act(() => {
        root.render(
          createElement(EquationModal, {
            editor,
            onClose: () => {},
          }),
        )
      })

      const tabBtn = container.querySelector<HTMLButtonElement>('.dt-mathtype-tab')
      expect(tabBtn).not.toBeNull()
      const tabMouseDown = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
      act(() => {
        tabBtn!.dispatchEvent(tabMouseDown)
      })
      expect(tabMouseDown.defaultPrevented).toBe(true)

      const host = container.querySelector<HTMLDivElement>('.dt-mathlive-host')
      expect(host).not.toBeNull()
      const hostMouseDown = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
      act(() => {
        host!.dispatchEvent(hostMouseDown)
      })
      expect(hostMouseDown.defaultPrevented).toBe(true)
    } finally {
      act(() => root.unmount())
      container.remove()
      editor.destroy()
    }

    const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
    const hostRule = css.match(/\.dt-mathlive-host \{([^}]*)\}/)
    const fieldRule = css.match(/\.dt-mathlive-field \{([^}]*)\}/)
    const modalRule = css.match(/\.equation-modal \{([^}]*)\}/)
    const mathliveModalRule = css.match(/\.dt-mathlive-modal \{([^}]*)\}/)

    expect(hostRule?.[1]).toMatch(/user-select:\s*text/)
    expect(hostRule?.[1]).toMatch(/pointer-events:\s*auto/)
    expect(hostRule?.[1]).toMatch(/padding:\s*0/)
    expect(fieldRule?.[1]).toMatch(/user-select:\s*text/)
    expect(fieldRule?.[1]).toMatch(/pointer-events:\s*auto/)
    expect(modalRule?.[1]).toMatch(/min-width:\s*min\(640px,\s*92vw\)/)
    expect(mathliveModalRule?.[1]).toMatch(/-webkit-app-region:\s*no-drag/)
  })

  it('propagates cursor font size to inserted inline and display OMML and preserves MathML/KaTeX script scaling', async () => {
    const source = await buildDocx({
      bodyXml: '<w:p><w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>velocity </w:t></w:r></w:p>',
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })

    try {
      editor.commands.setTextSelection(10)
      insertInlineEquationFromLatex(editor, 'v_2 - v_1')

      let inlineNode: ReturnType<typeof editor.state.doc.nodeAt> = null
      let inlinePos = -1
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name === 'docInlineMath') {
          inlineNode = node
          inlinePos = pos
          return false
        }
      })
      expect(inlineNode).not.toBeNull()
      expect(inlineNode!.attrs.sizeHalfPoints).toBe(32)
      expect(inlineNode!.attrs.display).toBe(false)
      expect(inlineNode!.attrs.omml).toContain('<w:rFonts w:ascii="Cambria Math"')
      expect(inlineNode!.attrs.omml).toContain('<w:sz w:val="32"/>')

      const inlineEl = editor.view.dom.querySelector<HTMLElement>('.doc-inline-math')
      expect(inlineEl).not.toBeNull()
      expect(inlineEl!.style.fontSize).toBe('16pt')
      expect(inlineEl!.innerHTML).toContain('v')
      expect(inlineEl!.innerHTML).not.toContain('displaystyle')

      // Re-editing the inline equation preserves its sizeHalfPoints and inline mode
      const container = document.createElement('div')
      document.body.appendChild(container)
      const root = createRoot(container)
      act(() => {
        root.render(
          createElement(EquationModal, {
            editor,
            editTarget: { kind: 'inline', pos: inlinePos, latex: 'v_2 - v_1' },
            onClose: () => {},
          }),
        )
      })
      const sqrtBtn = [...container.querySelectorAll<HTMLButtonElement>('.dt-mathtype-btn')].find(
        (b) => b.textContent === '√x',
      )
      expect(sqrtBtn).toBeDefined()
      act(() => {
        sqrtBtn!.click()
      })
      act(() => {
        container.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')!.click()
      })
      act(() => root.unmount())
      container.remove()

      const updated = editor.state.doc.nodeAt(inlinePos)
      expect(updated?.attrs.latex).toContain('\\sqrt')
      expect(updated?.attrs.sizeHalfPoints).toBe(32)
      expect(updated?.attrs.display).toBe(false)
      expect(updated?.attrs.omml).toContain('<w:sz w:val="32"/>')

      // Verify CSS no longer overrides script sizing with 1em !important / math-depth: 0 !important
      const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
      expect(css).not.toContain('math-depth: 0 !important')
      expect(css).not.toMatch(/\.katex[^}]*font-size:\s*1em\s*!important/)
      const formulaRule = css.match(/\.doc-formula-math\s*\{([^}]*)\}/)
      expect(formulaRule?.[1]).toMatch(/font-size:\s*inherit/)
      expect(formulaRule?.[1]).not.toMatch(/font-size:\s*16px/)
    } finally {
      editor.destroy()
    }
  })

  it('renders percentages (85%) and plain-run relations (≠, ≈) without KaTeX errors and falls back to MathML on invalid LaTeX', async () => {
    const bodyXml =
      '<w:p>' +
      '<m:oMath><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>85%</m:t></m:r></m:oMath>' +
      '<w:r><w:t xml:space="preserve"> and </w:t></w:r>' +
      '<m:oMath><m:r><m:t>t</m:t></m:r><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>≠</m:t></m:r><m:r><m:t>0</m:t></m:r></m:oMath>' +
      '</w:p>'
    const bytes = await buildDocx({ bodyXml })
    const parsed = await parseDocx(bytes)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })

    try {
      editor.commands.focus('end')
      insertInlineEquationFromLatex(editor, '85%')
      insertInlineEquationFromLatex(editor, '\\text{85%}')

      const mathEls = editor.view.dom.querySelectorAll('span[data-inline-math]')
      expect(mathEls.length).toBe(4)
      for (const el of mathEls) {
        expect(el.querySelector('.katex-error')).toBeNull()
      }
      expect(mathEls[0]!.textContent).toContain('85%')
      expect(mathEls[1]!.textContent).toContain('t')
      expect(mathEls[1]!.textContent).toContain('0')
      expect(mathEls[2]!.textContent).toContain('85%')
      expect(mathEls[3]!.textContent).toContain('85%')

      // Verify MathML fallback activates when KaTeX encounters an unsupported command
      editor.commands.insertContent({
        type: 'docInlineMath',
        attrs: {
          omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
          mathml: '<math display="inline"><mrow><mi>x</mi></mrow></math>',
          latex: '\\unsupportedKatexMacro{x}',
          text: 'x',
        },
      })
      const allMath = editor.view.dom.querySelectorAll('span[data-inline-math]')
      const fallbackEl = allMath[allMath.length - 1]!
      expect(fallbackEl.querySelector('.katex-error')).toBeNull()
      expect(fallbackEl.innerHTML).toContain('<math')
    } finally {
      editor.destroy()
    }
  })
})
