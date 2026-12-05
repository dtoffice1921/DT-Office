import { describe, expect, it } from 'vitest'
import { latexToOmml } from '@genoffice/docx-engine'
import {
  rawLatexToInlineMathNode,
  sanitizeLatexForDisplay,
  splitRawLatexRuns,
} from '../src/renderer/editor/equation'

describe('raw LaTeX inline display and PUA/box sanitization', () => {
  it('cleans broken box glyphs between numbers and units while keeping valid LaTeX', () => {
    expect(sanitizeLatexForDisplay('\\displaystyle n_{H_{2}} = \\frac{4}{2} = 2□mol')).toBe(
      '\\displaystyle n_{H_{2}} = \\frac{4}{2} = 2\\ mol',
    )
    expect(sanitizeLatexForDisplay('0,25\uE001mol')).toBe('0,25\\ mol')
  })

  it('splits bare \\displaystyle expressions and keeps trailing period outside math', () => {
    const pieces = splitRawLatexRuns(
      '\\displaystyle n_{H_{2}} = \\frac{4}{2} = 2□mol.',
    )
    expect(pieces).toEqual([
      {
        type: 'math',
        latex: '\\displaystyle n_{H_{2}} = \\frac{4}{2} = 2\\ mol',
        display: false,
      },
      {
        type: 'text',
        text: '.',
      },
    ])
  })

  it('stops bare \\displaystyle expressions before Vietnamese prose words', () => {
    const pieces = splitRawLatexRuns(
      'Tính \\displaystyle n_{CO_{2}} = \\frac{22}{12 + 32} = 0,5□mol nên thu được',
    )
    expect(pieces).toEqual([
      { type: 'text', text: 'Tính ' },
      {
        type: 'math',
        latex: '\\displaystyle n_{CO_{2}} = \\frac{22}{12 + 32} = 0,5\\ mol',
        display: false,
      },
      { type: 'text', text: ' nên thu được' },
    ])
  })

  it('leaves plain currency dollars untouched while parsing $...$ LaTeX formulas', () => {
    expect(splitRawLatexRuns('Giá là $100 hoặc $50')).toEqual([
      { type: 'text', text: 'Giá là $100 hoặc $50' },
    ])
    expect(splitRawLatexRuns('Ta có $\\frac{4}{2} = 2$ mol')).toEqual([
      { type: 'text', text: 'Ta có ' },
      { type: 'math', latex: '\\frac{4}{2} = 2', display: false },
      { type: 'text', text: ' mol' },
    ])
  })

  it('builds docInlineMath node and converts \\displaystyle LaTeX to OMML cleanly', () => {
    expect(() => latexToOmml('\\displaystyle n_{H_{2}} = \\frac{4}{2}')).not.toThrow()
    const node = rawLatexToInlineMathNode('\\displaystyle n_{H_{2}} = \\frac{4}{2} = 2□mol', false)
    expect(node.type).toBe('docInlineMath')
    expect(node.attrs?.latex).toBe('\\displaystyle n_{H_{2}} = \\frac{4}{2} = 2\\ mol')
    expect(String(node.attrs?.omml)).toContain('<m:f>')
  })
})
