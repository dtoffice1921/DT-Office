import type { Editor } from '@tiptap/core'
import {
  escapeXmlText,
  latexToOmml,
  mathParagraphXml,
  mathTokensOf,
  ommlToMathML,
  type LatexToOmmlOptions,
} from '@genoffice/docx-engine'
import { t } from '../i18n/locale'
import type { PmNode } from './convert'

/**
 * Clean broken missing-glyph/PUA space characters (e.g. '2□mol' -> '2\ mol')
 * and escape unescaped '%' so KaTeX/MathLive never treat percentages like
 * '85%' as LaTeX comments, while preserving legitimate math symbols.
 */
export function sanitizeLatexForDisplay(latex: string): string {
  return latex
    .replace(/(?<=[0-9A-Za-z}\])\]])[\u25a1\u25fb\uFFFD\uE000-\uF8FF]+(?=[A-Za-z])/g, '\\ ')
    .replace(/[\uE000-\uF8FF]/g, ' ')
    .replace(/(\\*)%/g, (m, slashes: string) => (slashes.length % 2 === 1 ? m : `${slashes}\\%`))
}

export type InlineLatexPiece =
  { type: 'text'; text: string } | { type: 'math'; latex: string; display: boolean }

function looksLikeInlineMathContent(inner: string): boolean {
  const s = inner.trim()
  if (!s) return false
  // Avoid matching plain currency amounts like "$100" or "$12.50"
  if (/^\d[\d,.\s]*$/.test(s)) return false
  return /\\[A-Za-z]+|[_^{}]|[=<>±×÷]|^[A-Za-z]\s*[=+\-*/]/.test(s)
}

function findBareDisplaystyleEnd(src: string, startAfterCmd: number): number {
  let depth = 0
  let i = startAfterCmd
  while (i < src.length) {
    const ch = src[i]!
    if (ch === '{') {
      depth++
      i++
      continue
    }
    if (ch === '}') {
      if (depth > 0) depth--
      i++
      continue
    }
    if (depth === 0) {
      if (ch === '\n' || ch === '\r' || ch === '\t') break
      // Stop if followed by whitespace + non-ASCII Vietnamese prose word
      if (ch === ' ') {
        const rest = src.slice(i + 1)
        const proseMatch = /^([A-Za-zÀ-ỹ]+)\b/.exec(rest)
        if (proseMatch && [...proseMatch[1]!].some((c) => c.charCodeAt(0) > 0x7f)) {
          break
        }
      }
    }
    i++
  }
  // Leave sentence-ending period/semicolon/comma/exclamation/question outside math
  let end = i
  while (end > startAfterCmd && /[.,;!?]/.test(src[end - 1]!)) {
    end--
  }
  return end
}

/**
 * Splits plain text runs that carry literal TeX/LaTeX markup (such as
 * bare `\displaystyle ...`, `\(...\)`, `\[...\]`, `$$...$$`, or `$...$`)
 * into plain text + inline math segments so imported/pasted LaTeX renders
 * as formatted equations instead of raw source text.
 */
export function splitRawLatexRuns(text: string): InlineLatexPiece[] {
  if (!text || (!text.includes('$') && !text.includes('\\'))) {
    return [{ type: 'text', text }]
  }

  const out: InlineLatexPiece[] = []
  let cursor = 0

  const pushText = (chunk: string) => {
    if (!chunk) return
    const prev = out[out.length - 1]
    if (prev && prev.type === 'text') prev.text += chunk
    else out.push({ type: 'text', text: chunk })
  }

  while (cursor < text.length) {
    // Find earliest candidate trigger
    const idxDollar = text.indexOf('$', cursor)
    const idxSlash = text.indexOf('\\', cursor)
    const next =
      idxDollar !== -1 && idxSlash !== -1
        ? Math.min(idxDollar, idxSlash)
        : Math.max(idxDollar, idxSlash)

    if (next === -1) {
      pushText(text.slice(cursor))
      break
    }

    if (next > cursor) {
      pushText(text.slice(cursor, next))
      cursor = next
    }

    // 1. Display $$...$$
    if (text.startsWith('$$', cursor)) {
      const close = text.indexOf('$$', cursor + 2)
      if (close !== -1) {
        const inner = sanitizeLatexForDisplay(text.slice(cursor + 2, close)).trim()
        if (inner) {
          out.push({ type: 'math', latex: inner, display: true })
          cursor = close + 2
          continue
        }
      }
      pushText('$$')
      cursor += 2
      continue
    }

    // 2. Inline $...$
    if (text[cursor] === '$') {
      const close = text.indexOf('$', cursor + 1)
      if (close !== -1 && !text.slice(cursor + 1, close).includes('\n')) {
        const inner = text.slice(cursor + 1, close)
        if (looksLikeInlineMathContent(inner)) {
          out.push({ type: 'math', latex: sanitizeLatexForDisplay(inner).trim(), display: false })
          cursor = close + 1
          continue
        }
      }
      pushText('$')
      cursor += 1
      continue
    }

    // 3. \[...\]
    if (text.startsWith('\\[', cursor)) {
      const close = text.indexOf('\\]', cursor + 2)
      if (close !== -1) {
        const inner = sanitizeLatexForDisplay(text.slice(cursor + 2, close)).trim()
        if (inner) {
          out.push({ type: 'math', latex: inner, display: true })
          cursor = close + 2
          continue
        }
      }
    }

    // 4. \(...\)
    if (text.startsWith('\\(', cursor)) {
      const close = text.indexOf('\\)', cursor + 2)
      if (close !== -1) {
        const inner = sanitizeLatexForDisplay(text.slice(cursor + 2, close)).trim()
        if (inner) {
          out.push({ type: 'math', latex: inner, display: false })
          cursor = close + 2
          continue
        }
      }
    }

    // 5. Bare \displaystyle ... (from Toggle TeX / SmartTest / PDF tools)
    const dispMatch = /^\\displaystyle(?![A-Za-z])\s*/.exec(text.slice(cursor))
    if (dispMatch) {
      const exprStart = cursor + dispMatch[0].length
      const exprEnd = findBareDisplaystyleEnd(text, exprStart)
      const body = text.slice(exprStart, exprEnd).trim()
      if (body) {
        out.push({
          type: 'math',
          latex: sanitizeLatexForDisplay(`\\displaystyle ${body}`).trim(),
          display: false,
        })
        cursor = exprEnd
        continue
      }
    }

    pushText(text[cursor]!)
    cursor += 1
  }

  return out.length > 0 ? out : [{ type: 'text', text }]
}

/**
 * Build a `docInlineMath` node from raw/recovered LaTeX, preserving fallback
 * `<m:r><m:t>` OMML when the subset parser does not cover a command.
 */
export function rawLatexToInlineMathNode(
  latex: string,
  display = false,
  marks?: PmNode['marks'],
): PmNode {
  const cleanLatex = sanitizeLatexForDisplay(latex).trim()
  const subsetLatex = cleanLatex.replace(/^\\displaystyle\s+/, '')
  let omml: string
  try {
    omml = `<m:oMath>${latexToOmml(subsetLatex)}</m:oMath>`
  } catch {
    omml = `<m:oMath><m:r><m:t xml:space="preserve">${escapeXmlText(subsetLatex)}</m:t></m:r></m:oMath>`
  }
  const mathml = inlineMathML(omml, display)
  return {
    type: 'docInlineMath',
    ...(marks && marks.length > 0 ? { marks } : {}),
    attrs: {
      omml,
      mathml,
      display,
      latex: cleanLatex,
      text: mathTokensOf(omml).join('') || subsetLatex,
    },
  }
}

/**
 * MathML for inline flow: keep inline compact style unless the source came
 * from a display equation wrapper (m:oMathPara in a table cell).
 */
export function inlineMathML(omml: string, display = false): string {
  return ommlToMathML(omml).replace(
    / display="block"/g,
    display ? ' display="inline" displaystyle="true"' : ' display="inline"',
  )
}

/**
 * Resolve the effective font size (in half-points) at a cursor position so
 * inserted OMML and preview match the surrounding paragraph or run size.
 */
export function resolveEquationSizeHalfPoints(
  editor: Editor,
  pos?: number,
  fallbackSizeHalfPoints?: number,
): number | undefined {
  const { doc, selection, storedMarks } = editor.state
  const targetPos =
    typeof pos === 'number' ? Math.max(0, Math.min(pos, doc.content.size)) : selection.from
  const fromMarks = (
    marks: readonly { type: { name: string }; attrs: Record<string, unknown> }[],
  ) => {
    const size = Number(marks.find((m) => m.type.name === 'docTextStyle')?.attrs?.sizeHalfPoints)
    return Number.isFinite(size) && size > 0 ? Math.round(size) : undefined
  }
  if (targetPos === selection.from && storedMarks) {
    const stored = fromMarks(storedMarks)
    if (stored) return stored
  }
  try {
    const $pos = doc.resolve(targetPos)
    const direct = fromMarks($pos.marks())
    if (direct) return direct
    const neighbor = $pos.nodeBefore ?? $pos.nodeAfter
    if (neighbor?.marks) {
      const nSize = fromMarks(neighbor.marks)
      if (nSize) return nSize
    }
  } catch {
    // Ignore invalid positions in detached editor states
  }
  if (
    typeof fallbackSizeHalfPoints === 'number' &&
    Number.isFinite(fallbackSizeHalfPoints) &&
    fallbackSizeHalfPoints > 0
  ) {
    return Math.round(fallbackSizeHalfPoints)
  }
  return undefined
}

/**
 * Normalize MathLive-specific LaTeX macros (\placeholder, \mleft, \mright,
 * \exponentialE, \imaginaryI, \differentialD) into standard LaTeX for OMML export.
 */
export function normalizeMathLiveLatex(latex: string): string {
  let out = sanitizeLatexForDisplay(latex)
    .replace(/\\placeholder(?:\[[^\]]*\])?\{([^{}]*)\}/g, '$1')
    .replace(/\\placeholder(?![A-Za-z])/g, '□')
    .replace(/\\mleft(?![A-Za-z])/g, '\\left')
    .replace(/\\mright(?![A-Za-z])/g, '\\right')
    .replace(/\\exponentialE(?![A-Za-z])/g, 'e')
    .replace(/\\imaginaryI(?![A-Za-z])/g, 'i')
    .replace(/\\differentialD(?![A-Za-z])/g, '\\mathrm{d}')
    .replace(/\\CapitalDifferentialD(?![A-Za-z])/g, '\\mathrm{D}')
    .trim()

  // Balance any unclosed \left delimiters with \right.
  const leftCount = (out.match(/\\left(?![A-Za-z])/g) ?? []).length
  const rightCount = (out.match(/\\right(?![A-Za-z])/g) ?? []).length
  if (leftCount > rightCount) {
    out += ' \\right.'.repeat(leftCount - rightCount)
  }
  return out
}

/**
 * Atomic inline formula node built from LaTeX (throws on unsupported syntax).
 * Flows with paragraph text; saves as a Run.math (<m:oMath> emitted verbatim).
 */
export function inlineEquationNodeJson(
  latex: string,
  options?: {
    sizeHalfPoints?: number
    display?: boolean
  },
): PmNode {
  const normalized = normalizeMathLiveLatex(latex)
  const ommlOptions: LatexToOmmlOptions = {
    mathFont: 'Cambria Math',
    ...(options?.sizeHalfPoints ? { sizeHalfPoints: options.sizeHalfPoints } : {}),
  }
  const inner = latexToOmml(normalized, ommlOptions)
  const omml = `<m:oMath>${inner}</m:oMath>`
  return {
    type: 'docInlineMath',
    attrs: {
      omml,
      mathml: inlineMathML(omml, !!options?.display),
      ...(options?.display ? { display: true } : {}),
      latex: normalized,
      text: mathTokensOf(omml).join('') || normalized,
      ...(options?.sizeHalfPoints ? { sizeHalfPoints: options.sizeHalfPoints } : {}),
    },
  }
}

export function equationBlockJson(
  latex: string,
  options?: {
    align?: 'left' | 'center' | 'right' | 'centerGroup'
    sizeHalfPoints?: number
  },
): PmNode {
  const normalized = normalizeMathLiveLatex(latex)
  const ommlOptions: LatexToOmmlOptions = {
    mathFont: 'Cambria Math',
    ...(options?.sizeHalfPoints ? { sizeHalfPoints: options.sizeHalfPoints } : {}),
  }
  const omml = latexToOmml(normalized, ommlOptions)
  const tokens = mathTokensOf(omml)
  const xmlAlign =
    options?.align === 'left' || options?.align === 'right' ? options.align : 'center'
  return {
    type: 'docProtected',
    attrs: {
      docxIndex: null,
      blockType: 'passthrough',
      label: t('editorEquation'),
      previewText: normalized,
      genXml: mathParagraphXml(omml, xmlAlign, ommlOptions),
      formulaDisplay: {
        tokens: tokens.length > 0 ? tokens : [normalized],
        mathml: ommlToMathML(`<m:oMath>${omml}</m:oMath>`),
        omml: `<m:oMath>${omml}</m:oMath>`,
        latex: normalized,
        ...(options?.align ? { align: options.align } : {}),
        ...(options?.sizeHalfPoints ? { sizeHalfPoints: options.sizeHalfPoints } : {}),
      },
    },
  }
}
