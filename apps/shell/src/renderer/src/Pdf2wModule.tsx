import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import JSZip from 'jszip'
import { latexToOmml } from '../../../../../packages/docx-engine/src/math'
import { escapeXmlAttr, escapeXmlText } from '../../../../../packages/docx-engine/src/xml-utils'
import { resolveEditorDefaultPrefs } from '@dtoffice/ui'
import type {
  Pdf2wChatSession,
  Pdf2wDataTable,
  Pdf2wFailedPage,
  Pdf2wPageExtraction,
  Pdf2wProgressEvent,
  Pdf2wQuestionItem,
  Pdf2wRecentPdf,
} from '../../shared/home-api'
import './pdf2w.css'

export interface Pdf2wFormatConfig {
  fontName: string
  fontSizePt: number
  textAlign: 'left' | 'right' | 'center' | 'justify'
  lineSpacing: number
  marginTopBottomCm: number
  marginLeftRightCm: number
  highlightHeadings: boolean
  calloutBoxes: boolean
  zebraTables: boolean
  pageNumbers: boolean
  chatCardStyle: boolean
}

const SAMPLE_PHYSICS_CHAT = `# Chuyên đề: Từ trường và Cảm ứng điện từ (Vật lý 12)

> **Tóm tắt lý thuyết trọng tâm:** Từ thông qua một diện tích $S$ đặt trong từ trường đều $\\vec{B}$ được xác định bởi công thức cơ bản dưới đây.

$$\\Phi = N \\cdot B \\cdot S \\cdot \\cos(\\alpha)$$

## 1. Bảng tổng hợp các đại lượng vật lý

| Đại lượng | Ký hiệu | Công thức tính | Đơn vị (SI) |
| :--- | :---: | :--- | :---: |
| Từ thông | $\\Phi$ | $\\Phi = B \\cdot S \\cdot \\cos\\alpha$ | Weber ($\\text{Wb}$) |
| Suất điện động cảm ứng | $e_c$ | $e_c = -\\frac{\\Delta \\Phi}{\\Delta t}$ | Vôn ($\\text{V}$) |
| Cảm ứng từ trong ống dây | $B$ | $B = 4\\pi \\cdot 10^{-7} \\cdot \\frac{N}{l} \\cdot I$ | Tesla ($\\text{T}$) |
| Lực từ (Lực Ampe) | $F$ | $F = B \\cdot I \\cdot l \\cdot \\sin\\theta$ | Newton ($\\text{N}$) |

## 2. Đề luyện tập chuẩn cấu trúc mới

PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn

Câu 1: Một khung dây phẳng diện tích $S = 20\\text{ cm}^2$ gồm $N = 100$ vòng dây đặt trong từ trường đều có cảm ứng từ $B = 0,05\\text{ T}$. Biết vectơ pháp tuyến hợp với $\\vec{B}$ một góc $\\alpha = 60^\\circ$. Từ thông qua khung dây là:
- **A.** $\\Phi = 5 \\cdot 10^{-3}\\text{ Wb}$
- **B.** $\\Phi = 8,66 \\cdot 10^{-3}\\text{ Wb}$
- **C.** $\\Phi = 10^{-2}\\text{ Wb}$
- **D.** $\\Phi = 2,5 \\cdot 10^{-3}\\text{ Wb}$

> **Lời giải chi tiết:**
> Áp dụng công thức tính từ thông qua khung dây có $N$ vòng:
> $$\\Phi = N \\cdot B \\cdot S \\cdot \\cos(60^\\circ) = 100 \\cdot 0,05 \\cdot (20 \\cdot 10^{-4}) \\cdot 0,5 = 5 \\cdot 10^{-3}\\text{ Wb}$$
> Vậy đáp án chính xác là **A**.`

// ============================================================================
// 1. UNIFIED PDF2W MATH & TEXT PROCESSING ENGINE
// ============================================================================

export function sanitizePlainText(text: string): string {
  if (!text) return ''
  let s = text.trim()
  if (s.startsWith('$$') && s.endsWith('$$') && s.length >= 4) {
    s = s.slice(2, -2).trim()
  } else if (s.startsWith('$') && s.endsWith('$') && s.length >= 2) {
    s = s.slice(1, -1).trim()
  }
  s = s.replace(/\$([^$]+)\$/g, '$1')
  s = s.replace(/\\(?:text|mathrm|mathbf|mathit|mathsf)\{([^{}]*)\}/g, '$1')
  s = s.replace(/\\frac\{([^{}]+)\}\{([^{}]+)\}/g, '($1)/($2)')
  s = s.replace(/\\sqrt\{([^{}]+)\}/g, '√($1)')
  const replacements: Record<string, string> = {
    '\\cdot': '·',
    '\\times': '×',
    '\\div': '÷',
    '\\pm': '±',
    '\\mp': '∓',
    '\\le': '≤',
    '\\leq': '≤',
    '\\ge': '≥',
    '\\geq': '≥',
    '\\ne': '≠',
    '\\neq': '≠',
    '\\approx': '≈',
    '\\infty': '∞',
    '\\pi': 'π',
    '\\alpha': 'α',
    '\\beta': 'β',
    '\\gamma': 'γ',
    '\\delta': 'δ',
    '\\Delta': 'Δ',
    '\\omega': 'ω',
    '\\Omega': 'Ω',
    '\\lambda': 'λ',
    '\\mu': 'μ',
    '\\phi': 'φ',
    '\\Phi': 'Φ',
    '\\theta': 'θ',
    '^\\circ': '°',
    '^{\\circ}': '°',
    '\\rightarrow': '→',
    '\\Rightarrow': '⇒',
    '\\Leftrightarrow': '⇔',
    '\\left': '',
    '\\right': '',
  }
  for (const [k, v] of Object.entries(replacements)) {
    s = s.split(k).join(v)
  }
  s = s.replace(/\\([a-zA-Z]+)/g, '$1')
  s = s.replace(/[{}]/g, '')
  return s
}

export function cleanLatex(latexStr: string): string {
  let s = latexStr.trim()
  const unicodeMap: Record<string, string> = {
    '×': ' \\times ',
    '÷': ' \\div ',
    '−': '-',
    '–': '-',
    '⋅': ' \\cdot ',
    '·': ' \\cdot ',
    '≤': ' \\le ',
    '≥': ' \\ge ',
    '≠': ' \\ne ',
    '≈': ' \\approx ',
    '±': ' \\pm ',
    '∞': ' \\infty ',
    '→': ' \\rightarrow ',
    '⇒': ' \\Rightarrow ',
    '⇔': ' \\Leftrightarrow ',
    '∆': ' \\Delta ',
    Δ: ' \\Delta ',
    π: ' \\pi ',
    α: ' \\alpha ',
    β: ' \\beta ',
    γ: ' \\gamma ',
    δ: ' \\delta ',
    ε: ' \\epsilon ',
    θ: ' \\theta ',
    λ: ' \\lambda ',
    μ: ' \\mu ',
    ω: ' \\omega ',
    Ω: ' \\Omega ',
    φ: ' \\phi ',
    Φ: ' \\Phi ',
    '°': '^\\circ ',
  }
  for (const [k, v] of Object.entries(unicodeMap)) {
    s = s.split(k).join(v)
  }
  s = s.replace(/\\(displaystyle|textstyle|scriptstyle|scriptscriptstyle|limits|nolimits)\b/g, '')
  s = s.replace(/\\(d|t)?frac\s*([0-9a-zA-Z])\s*([0-9a-zA-Z])(?![0-9a-zA-Z{])/g, '\\frac{$2}{$3}')
  s = s.replace(/\\sqrt\s*([0-9a-zA-Z])(?![0-9a-zA-Z{])/g, '\\sqrt{$1}')

  const openBraces = (s.match(/\{/g) || []).length
  const closeBraces = (s.match(/\}/g) || []).length
  if (openBraces > closeBraces) {
    s += '}'.repeat(openBraces - closeBraces)
  } else if (closeBraces > openBraces) {
    s = '{'.repeat(closeBraces - openBraces) + s
  }
  return s.trim()
}

export function isTrivialNumberOrUnit(latexStr: string): boolean {
  let s = latexStr.trim()
  if (!s) return true
  s = s.replace(/\\(?:text|mathrm)\{([^{}]*)\}/g, '$1').trim()
  if (/^[+-]?\d+(?:[.,]\d+)?%?$/.test(s)) return true
  if (
    /^[+-]?\d+(?:[.,]\d+)?\s*(?:g|kg|mg|m|cm|mm|km|s|ms|h|phút|giây|l|ml|L|mL|mol|M|V|mV|kV|A|mA|W|kW|MW|J|kJ|Hz|kHz|MHz|Pa|kPa|atm|bar|N|kN|K|rad|wb|Wb|T|H|F|C|eV|MeV|u|amu)$/i.test(
      s,
    )
  ) {
    return true
  }
  return false
}

export function latexToOmmlXml(latexStr: string, displayMode = false): string | null {
  const cleaned = cleanLatex(latexStr)
  if (!cleaned) return null
  try {
    const ommlInner = latexToOmml(cleaned)
    if (!ommlInner || !ommlInner.trim()) return null
    if (displayMode) {
      return `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${ommlInner}</m:oMath></m:oMathPara>`
    }
    return `<m:oMath>${ommlInner}</m:oMath>`
  } catch {
    return null
  }
}

interface RunStyleOpts {
  fontName: string
  fontSizePt: number
  bold?: boolean
  italic?: boolean
  colorHex?: string
  shadingHex?: string
}

function buildRunPrXml(opts: RunStyleOpts): string {
  const halfPt = Math.round(opts.fontSizePt * 2)
  const fontAttr = escapeXmlAttr(opts.fontName)
  const parts: string[] = [
    `<w:rFonts w:ascii="${fontAttr}" w:hAnsi="${fontAttr}" w:cs="${fontAttr}" w:eastAsia="${fontAttr}"/>`,
    `<w:sz w:val="${halfPt}"/>`,
    `<w:szCs w:val="${halfPt}"/>`,
  ]
  if (opts.bold) {
    parts.push('<w:b/>', '<w:bCs/>')
  }
  if (opts.italic) {
    parts.push('<w:i/>', '<w:iCs/>')
  }
  if (opts.colorHex) {
    parts.push(`<w:color w:val="${escapeXmlAttr(opts.colorHex.replace('#', ''))}"/>`)
  }
  if (opts.shadingHex) {
    parts.push(
      `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(opts.shadingHex.replace('#', ''))}"/>`,
    )
  }
  return `<w:rPr>${parts.join('')}</w:rPr>`
}

function buildTextRunXml(text: string, opts: RunStyleOpts): string {
  if (!text) return ''
  const rPr = buildRunPrXml(opts)
  // Handle tabs if present in text
  const segments = text.split('\t')
  if (segments.length === 1) {
    return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r>`
  }
  const out: string[] = []
  segments.forEach((seg, idx) => {
    if (seg) {
      out.push(`<w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(seg)}</w:t></w:r>`)
    }
    if (idx < segments.length - 1) {
      out.push(`<w:r>${rPr}<w:tab/></w:r>`)
    }
  })
  return out.join('')
}

function renderFormattedTextRunsXml(text: string, baseOpts: RunStyleOpts): string {
  if (!text) return ''
  const cleanText = sanitizePlainText(text)
  const tokens = cleanText.split(/(\*\*.*?\*\*|\*[^*\n]+\*|`[^`\n]+`)/g)
  const out: string[] = []
  for (const token of tokens) {
    if (!token) continue
    if (token.startsWith('**') && token.endsWith('**') && token.length > 4) {
      out.push(buildTextRunXml(token.slice(2, -2), { ...baseOpts, bold: true }))
    } else if (token.startsWith('*') && token.endsWith('*') && token.length > 2) {
      out.push(buildTextRunXml(token.slice(1, -1), { ...baseOpts, italic: true }))
    } else if (token.startsWith('`') && token.endsWith('`') && token.length > 2) {
      out.push(
        buildTextRunXml(token.slice(1, -1), {
          ...baseOpts,
          fontName: 'Consolas',
          fontSizePt: Math.max(9, baseOpts.fontSizePt - 1),
          colorHex: '5B21B6',
        }),
      )
    } else {
      out.push(buildTextRunXml(token, baseOpts))
    }
  }
  return out.join('')
}

export function renderMixedRunsXml(text: string, baseOpts: RunStyleOpts): string {
  if (!text) return ''
  const inlineMathPattern = /(\\\([\s\S]*?\\\)|(?<!\$)\$(?!\$)[^\n$]+?(?<!\$)\$(?!\$))/g
  const parts = text.split(inlineMathPattern)
  const out: string[] = []

  for (const part of parts) {
    if (!part) continue
    let isMath = false
    let latexContent = ''
    if (part.startsWith('\\(') && part.endsWith('\\)') && part.length >= 4) {
      isMath = true
      latexContent = part.slice(2, -2)
    } else if (
      part.startsWith('$') &&
      part.endsWith('$') &&
      !part.startsWith('$$') &&
      part.length >= 2
    ) {
      isMath = true
      latexContent = part.slice(1, -1)
    }

    if (isMath) {
      if (isTrivialNumberOrUnit(latexContent)) {
        out.push(renderFormattedTextRunsXml(sanitizePlainText(latexContent), baseOpts))
      } else {
        const omml = latexToOmmlXml(latexContent, false)
        if (omml) {
          out.push(omml)
        } else {
          out.push(renderFormattedTextRunsXml(sanitizePlainText(latexContent), baseOpts))
        }
      }
    } else {
      out.push(renderFormattedTextRunsXml(part, baseOpts))
    }
  }
  return out.join('')
}

function mapJcVal(
  align: 'left' | 'right' | 'center' | 'justify',
): 'left' | 'right' | 'center' | 'both' {
  return align === 'justify' ? 'both' : align
}

interface ParagraphXmlOpts {
  align?: 'left' | 'right' | 'center' | 'justify'
  spaceBeforePt?: number
  spaceAfterPt?: number
  lineSpacing?: number
  leftIndentCm?: number
  firstLineIndentCm?: number
  tabStopsCm?: number[]
  bottomBorderHex?: string
  leftBorderHex?: string
  shadingHex?: string
}

function buildParagraphXml(runsXml: string, pOpts: ParagraphXmlOpts = {}): string {
  const pPrParts: string[] = []
  if (pOpts.align) {
    pPrParts.push(`<w:jc w:val="${mapJcVal(pOpts.align)}"/>`)
  }
  const beforeTwips = Math.round((pOpts.spaceBeforePt ?? 0) * 20)
  const afterTwips = Math.round((pOpts.spaceAfterPt ?? 4) * 20)
  const lineTwips = Math.round((pOpts.lineSpacing ?? 1.15) * 240)
  pPrParts.push(
    `<w:spacing w:before="${beforeTwips}" w:after="${afterTwips}" w:line="${lineTwips}" w:lineRule="auto"/>`,
  )
  if (pOpts.leftIndentCm !== undefined || pOpts.firstLineIndentCm !== undefined) {
    const leftTwips = Math.round((pOpts.leftIndentCm ?? 0) * 567)
    const firstLineAttr =
      pOpts.firstLineIndentCm !== undefined
        ? pOpts.firstLineIndentCm < 0
          ? ` w:hanging="${Math.round(Math.abs(pOpts.firstLineIndentCm) * 567)}"`
          : ` w:firstLine="${Math.round(pOpts.firstLineIndentCm * 567)}"`
        : ''
    pPrParts.push(`<w:ind w:left="${leftTwips}"${firstLineAttr}/>`)
  }
  if (pOpts.tabStopsCm && pOpts.tabStopsCm.length > 0) {
    const tabs = pOpts.tabStopsCm
      .map((cm) => `<w:tab w:val="left" w:pos="${Math.round(cm * 567)}"/>`)
      .join('')
    pPrParts.push(`<w:tabs>${tabs}</w:tabs>`)
  }
  if (pOpts.bottomBorderHex || pOpts.leftBorderHex) {
    const bdrParts: string[] = []
    if (pOpts.bottomBorderHex) {
      bdrParts.push(
        `<w:bottom w:val="single" w:sz="12" w:space="4" w:color="${escapeXmlAttr(pOpts.bottomBorderHex.replace('#', ''))}"/>`,
      )
    }
    if (pOpts.leftBorderHex) {
      bdrParts.push(
        `<w:left w:val="single" w:sz="24" w:space="8" w:color="${escapeXmlAttr(pOpts.leftBorderHex.replace('#', ''))}"/>`,
      )
    }
    pPrParts.push(`<w:pBdr>${bdrParts.join('')}</w:pBdr>`)
  }
  if (pOpts.shadingHex) {
    pPrParts.push(
      `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(pOpts.shadingHex.replace('#', ''))}"/>`,
    )
  }
  return `<w:p><w:pPr>${pPrParts.join('')}</w:pPr>${runsXml}</w:p>`
}

function buildSingleCellBoxXml(
  innerParagraphsXml: string,
  opts: {
    fillHex: string
    leftBorderHex?: string
    boxBorderHex?: string
  },
): string {
  const bdr = opts.leftBorderHex
    ? `<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
       <w:left w:val="single" w:sz="24" w:space="0" w:color="${opts.leftBorderHex.replace('#', '')}"/>
       <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
       <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>`
    : `<w:top w:val="single" w:sz="6" w:space="0" w:color="${(opts.boxBorderHex || 'DDD6FE').replace('#', '')}"/>
       <w:left w:val="single" w:sz="6" w:space="0" w:color="${(opts.boxBorderHex || 'DDD6FE').replace('#', '')}"/>
       <w:bottom w:val="single" w:sz="6" w:space="0" w:color="${(opts.boxBorderHex || 'DDD6FE').replace('#', '')}"/>
       <w:right w:val="single" w:sz="6" w:space="0" w:color="${(opts.boxBorderHex || 'DDD6FE').replace('#', '')}"/>`

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:tblBorders>${bdr}</w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="120" w:type="dxa"/>
        <w:bottom w:w="120" w:type="dxa"/>
        <w:left w:w="180" w:type="dxa"/>
        <w:right w:w="180" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>
    <w:tr>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="5000" w:type="pct"/>
          <w:shd w:val="clear" w:color="auto" w:fill="${opts.fillHex.replace('#', '')}"/>
        </w:tcPr>
        ${innerParagraphsXml}
      </w:tc>
    </w:tr>
  </w:tbl>`
}

// ============================================================================
// 2. MARKDOWN / CHAT SESSION -> WORD (.DOCX) CONVERTER
// ============================================================================

function parseMarkdownTableRow(rowStr: string): string[] {
  let s = rowStr.trim()
  if (s.startsWith('|')) s = s.slice(1)
  if (s.endsWith('|')) s = s.slice(0, -1)
  return s.split('|').map((c) => c.trim())
}

function isMarkdownTableSeparator(rowStr: string): boolean {
  const cells = parseMarkdownTableRow(rowStr)
  if (cells.length === 0) return false
  return cells.every((c) => /^:?-{2,}:?$/.test(c.trim()))
}

function buildMarkdownTableXml(tableLines: string[], config: Pdf2wFormatConfig): string {
  const parsedRows: string[][] = []
  const alignments: Array<'left' | 'center' | 'right'> = []

  for (let i = 0; i < tableLines.length; i++) {
    const line = tableLines[i]!
    if (i === 1 && isMarkdownTableSeparator(line)) {
      for (const c of parseMarkdownTableRow(line)) {
        const s = c.trim()
        if (s.startsWith(':') && s.endsWith(':')) alignments.push('center')
        else if (s.endsWith(':')) alignments.push('right')
        else alignments.push('left')
      }
      continue
    }
    parsedRows.push(parseMarkdownTableRow(line))
  }

  if (parsedRows.length === 0) return ''
  const numCols = Math.max(...parsedRows.map((r) => r.length))
  if (numCols === 0) return ''

  const colWidthTwips = Math.floor(9300 / numCols)
  const gridCols = Array.from({ length: numCols })
    .map(() => `<w:gridCol w:w="${colWidthTwips}"/>`)
    .join('')

  const rowsXml = parsedRows
    .map((rowData, rIdx) => {
      const isHeader = rIdx === 0
      const fillHex = isHeader
        ? '5B21B6'
        : config.zebraTables && rIdx % 2 === 1
          ? 'F5F3FF'
          : 'FFFFFF'
      const textColor = isHeader ? 'FFFFFF' : undefined

      const cellsXml = Array.from({ length: numCols })
        .map((_, cIdx) => {
          const cellText = cIdx < rowData.length ? rowData[cIdx]! : ''
          const align = isHeader ? 'center' : cIdx < alignments.length ? alignments[cIdx]! : 'left'
          const runs = renderMixedRunsXml(cellText, {
            fontName: config.fontName,
            fontSizePt: Math.max(9.5, config.fontSizePt - 0.5),
            bold: isHeader,
            colorHex: textColor,
          })
          const pXml = buildParagraphXml(runs, {
            align,
            spaceBeforePt: 2,
            spaceAfterPt: 2,
            lineSpacing: 1.15,
          })
          return `<w:tc>
            <w:tcPr>
              <w:tcW w:w="${colWidthTwips}" w:type="dxa"/>
              <w:vAlign w:val="center"/>
              <w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>
            </w:tcPr>
            ${pXml}
          </w:tc>`
        })
        .join('')

      return `<w:tr>${cellsXml}</w:tr>`
    })
    .join('')

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:jc w:val="center"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="DDD6FE"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="DDD6FE"/>
      </w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="100" w:type="dxa"/>
        <w:bottom w:w="100" w:type="dxa"/>
        <w:left w:w="140" w:type="dxa"/>
        <w:right w:w="140" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    <w:tblGrid>${gridCols}</w:tblGrid>
    ${rowsXml}
  </w:tbl>
  ${buildParagraphXml('', { spaceAfterPt: 4 })}`
}

const ROMAN_OUTLINE_REGEX = /^(X{0,2}(?:IX|IV|V?I{1,3})|V|X|XV|XX)$/i

export interface HierarchicalHeadingMatch {
  level: 1 | 2 | 3
  fullText: string
}

export function detectHierarchicalHeading(line: string): HierarchicalHeadingMatch | null {
  const trimmed = line.trim()
  if (!trimmed) return null

  // Ignore lines that are questions
  if (trimmed.endsWith('?')) return null

  // Ignore lines that are math formulas or start with math delimiters
  if (trimmed.startsWith('$') || trimmed.startsWith('\\[') || trimmed.startsWith('\\(')) return null

  // Strip optional markdown bold wrapping: **I. Heading** -> I. Heading
  let cleanLine = trimmed
  if (cleanLine.startsWith('**') && cleanLine.endsWith('**') && cleanLine.length > 4) {
    cleanLine = cleanLine.slice(2, -2).trim()
  }

  if (cleanLine.endsWith('?')) return null

  // 1. Level 1: Roman Numerals (I., II., III., IV., V., etc., with optional prefix Phần/Mục/Chương)
  const romanMatch = cleanLine.match(
    /^(?:(?:Phần|Mục|Chương)\s+)?([IVXLCDM]+)\s*([.:)///-]|\s+-)\s+(.+)$/i,
  )
  if (romanMatch) {
    const romanStr = romanMatch[1]!
    const rest = romanMatch[3]!.trim()
    if (ROMAN_OUTLINE_REGEX.test(romanStr) && rest.length > 0 && /[a-zA-ZÀ-ỹ]/.test(rest)) {
      // Must not be a short exam answer option like I. 10 Wb
      if (!/^\$?[0-9,.]+\s*(?:Wb|V|A|N|J|m\/s|cm|kg|Hz|Ω)?\$?$/i.test(rest)) {
        return { level: 1, fullText: cleanLine }
      }
    }
  }

  // 2. Level 3: Decimal sub-levels (e.g. 1.1., 1.2., 2.1., 1.1.1.)
  const subNumMatch = cleanLine.match(/^(\d+\.\d+(?:\.\d+)*)\s*([.:)///-]|\s+-)?\s+(.+)$/)
  if (subNumMatch) {
    const rest = subNumMatch[3]!.trim()
    if (rest.length > 0 && !rest.endsWith('?') && /[a-zA-ZÀ-ỹ]/.test(rest)) {
      // Must not be a date or year
      if (!/^\d{4}\b/.test(rest)) {
        // Disallow long narrative paragraphs with multiple full sentences
        const hasMultipleSentences = /[.!?]\s+[A-ZÀ-Ỹ]/.test(rest) && rest.length > 140
        if (!hasMultipleSentences) {
          return { level: 3, fullText: cleanLine }
        }
      }
    }
  }

  // 3. Level 2: Arabic numbers (e.g. 1., 2., 3., 1), 2), 1:, 1/, (1))
  const arabicMatch = cleanLine.match(
    /^(?:(?:\(\s*(\d+)\s*\)\s*([.:/-])?)|(?:(\d+)\s*([.:)///-]|\s+-)))\s+(.+)$/,
  )
  if (arabicMatch) {
    const rest = arabicMatch[5]!.trim()
    if (rest.length > 0 && !rest.endsWith('?') && /[a-zA-ZÀ-ỹ]/.test(rest)) {
      // Must not be a year (e.g. 1. 2025), percentage, or pure numeric value
      if (!/^(?:\d{4}|[0-9,.]+\s*[%$])/.test(rest)) {
        // Disallow long narrative paragraphs with multiple full sentences
        const hasMultipleSentences = /[.!?]\s+[A-ZÀ-Ỹ]/.test(rest) && rest.length > 140
        if (!hasMultipleSentences) {
          return { level: 2, fullText: cleanLine }
        }
      }
    }
  }

  // 4. Level 3: Letter headings (e.g. a., b., c., a), b), (a), (b))
  const letterMatch = cleanLine.match(
    /^(?:(?:\(\s*([a-zA-Z])\s*\)\s*([.:/-])?)|(?:([a-zA-Z])\s*([.:)///-]|\s+-)))\s+(.+)$/,
  )
  if (letterMatch) {
    const letter = letterMatch[1] || letterMatch[3]!
    const rest = letterMatch[5]!.trim()
    if (rest.length > 0 && !rest.endsWith('?') && /[a-zA-ZÀ-ỹ]/.test(rest)) {
      // Lowercase letters: a., b., c., d... -> definitely a Level 3 outline heading
      if (/^[a-z]$/.test(letter)) {
        const hasMultipleSentences = /[.!?]\s+[A-ZÀ-Ỹ]/.test(rest) && rest.length > 140
        if (!hasMultipleSentences) {
          return { level: 3, fullText: cleanLine }
        }
      } else {
        // Uppercase letters: filter out multiple choice exam options
        const isExamOption =
          /^(?:[0-9,.]+\s*(?:Wb|V|A|N|J|m|s|kg|Hz|Ω|%|\$)?|Đúng|Sai|\$|Đáp án)/i.test(rest) ||
          rest.length < 30
        if (!isExamOption) {
          const hasMultipleSentences = /[.!?]\s+[A-ZÀ-Ỹ]/.test(rest) && rest.length > 140
          if (!hasMultipleSentences) {
            return { level: 3, fullText: cleanLine }
          }
        }
      }
    }
  }

  return null
}

export function buildTwoColumnHeaderTableXml(
  leftLines: string[],
  rightLines: string[],
  config: Pdf2wFormatConfig,
): string {
  const leftParagraphsXml = leftLines
    .filter((l) => l.trim().length > 0)
    .map((l, idx) => {
      const isTopOrg = idx === 0
      const runs = renderMixedRunsXml(l.trim(), {
        fontName: config.fontName,
        fontSizePt: isTopOrg ? config.fontSizePt : Math.max(9.5, config.fontSizePt - 1),
        bold: true,
        colorHex: '000000',
      })
      return buildParagraphXml(runs, {
        align: 'center',
        spaceBeforePt: 1,
        spaceAfterPt: 1,
        lineSpacing: 1.1,
      })
    })
    .join('')

  const rightParagraphsXml = rightLines
    .filter((l) => l.trim().length > 0)
    .map((l) => {
      const isMotto = /Độc lập/i.test(l)
      const runs = renderMixedRunsXml(l.trim(), {
        fontName: config.fontName,
        fontSizePt: isMotto ? Math.max(9.5, config.fontSizePt - 0.5) : config.fontSizePt,
        bold: true,
        colorHex: '000000',
      })
      return buildParagraphXml(runs, {
        align: 'center',
        spaceBeforePt: 1,
        spaceAfterPt: 1,
        lineSpacing: 1.1,
      })
    })
    .join('')

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:jc w:val="center"/>
      <w:tblBorders>
        <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      </w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="60" w:type="dxa"/>
        <w:bottom w:w="60" w:type="dxa"/>
        <w:left w:w="100" w:type="dxa"/>
        <w:right w:w="100" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    <w:tblGrid>
      <w:gridCol w:w="4650"/>
      <w:gridCol w:w="4650"/>
    </w:tblGrid>
    <w:tr>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="2500" w:type="pct"/>
          <w:vAlign w:val="top"/>
        </w:tcPr>
        ${leftParagraphsXml || buildParagraphXml('')}
      </w:tc>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="2500" w:type="pct"/>
          <w:vAlign w:val="top"/>
        </w:tcPr>
        ${rightParagraphsXml || buildParagraphXml('')}
      </w:tc>
    </w:tr>
  </w:tbl>
  ${buildParagraphXml('', { spaceAfterPt: 6 })}`
}

export function tryParseTwoColumnHeader(
  lines: string[],
  startIndex: number,
  config: Pdf2wFormatConfig,
): { headerXml: string; nextIndex: number } | null {
  let idx = startIndex
  while (idx < lines.length && !lines[idx]!.trim()) {
    idx++
  }
  if (idx >= lines.length) return null

  const isOrgText = (s: string) =>
    /(?:TRƯỜNG|Trường|THPT|THCS|SỞ\s+(?:GD|GIÁO)|Sở\s+(?:GD|Giáo)|PHÒNG\s+(?:GD|GIÁO)|Phòng\s+(?:GD|Giáo)|BỘ\s+(?:GD|GIÁO)|Bộ\s+(?:GD|Giáo)|TỔ\s+|Tổ\s+|KHOA\s+|Khoa\s+|UBND|ỦY BAN|Ủy ban|BAN GIÁM HIỆU)/i.test(
      s,
    )

  const isMottoText = (s: string) =>
    /(?:CỘNG HÒA XÃ HỘI|Cộng hòa xã hội|Độc lập\s*[-–]\s*Tự do|ĐỘC LẬP\s*[-–]\s*TỰ DO|NĂM HỌC\s+\d+|Năm học\s+\d+)/i.test(
      s,
    )

  // 1. Check for tab or multi-space (>= 3 spaces) separated columns on the same lines
  const leftLines: string[] = []
  const rightLines: string[] = []
  let scanIdx = idx
  let foundSplit = false

  while (scanIdx < Math.min(lines.length, idx + 8)) {
    const raw = lines[scanIdx]!.trim()
    if (!raw) {
      if (foundSplit) break
      scanIdx++
      continue
    }
    // Stop if we hit a lesson title or section heading
    if (/^(?:BÀI|Bài|TIẾT|Tiết|CHỦ ĐỀ|Chủ đề|MÔN|Môn|KẾ HOẠCH|GIÁO ÁN|I\.|#)/i.test(raw)) {
      break
    }
    const parts = raw
      .split(/\t|\s{3,}/)
      .map((p) => p.trim())
      .filter(Boolean)
    if (parts.length >= 2) {
      const pLeft = parts[0]!
      const pRight = parts.slice(1).join(' ')
      if (isOrgText(pLeft) || isMottoText(pRight) || foundSplit) {
        leftLines.push(pLeft)
        rightLines.push(pRight)
        foundSplit = true
        scanIdx++
        continue
      }
    }
    break
  }

  if (foundSplit && leftLines.length > 0 && rightLines.length > 0) {
    return {
      headerXml: buildTwoColumnHeaderTableXml(leftLines, rightLines, config),
      nextIndex: scanIdx,
    }
  }

  // 2. Check for sequential block of Org lines and Motto lines
  scanIdx = idx
  const seqLeft: string[] = []
  const seqRight: string[] = []

  while (scanIdx < Math.min(lines.length, idx + 10)) {
    const raw = lines[scanIdx]!.trim()
    if (!raw) {
      scanIdx++
      continue
    }
    // Stop if we hit a lesson title or section heading
    if (/^(?:BÀI|Bài|TIẾT|Tiết|CHỦ ĐỀ|Chủ đề|MÔN|Môn|KẾ HOẠCH|GIÁO ÁN|I\.|#)/i.test(raw)) {
      break
    }
    if (isOrgText(raw)) {
      seqLeft.push(raw)
      scanIdx++
      continue
    }
    if (isMottoText(raw)) {
      seqRight.push(raw)
      scanIdx++
      continue
    }
    // Filter out dashed/underline separators under motto
    if (/^[-–—_*]{3,}$/.test(raw)) {
      scanIdx++
      continue
    }
    break
  }

  if (seqLeft.length > 0 && seqRight.length > 0) {
    return {
      headerXml: buildTwoColumnHeaderTableXml(seqLeft, seqRight, config),
      nextIndex: scanIdx,
    }
  }

  return null
}

export interface LessonTitleMatch {
  kind: 'main-title' | 'sub-title' | 'duration'
  text: string
}

export function detectLessonTitleOrTopic(line: string): LessonTitleMatch | null {
  const trimmed = line.trim()
  if (!trimmed || trimmed.endsWith('?')) return null

  // Strip bold markdown if present
  let clean = trimmed
  if (clean.startsWith('**') && clean.endsWith('**') && clean.length > 4) {
    clean = clean.slice(2, -2).trim()
  }

  // 1. Duration / Period info in parentheses or standalone
  // e.g. (Thời lượng: 2 tiết), Thời lượng: 1 tiết, (Thời gian làm bài: 45 phút)
  if (/^\(?\s*(?:Thời lượng|Thời gian làm bài)\s*[:\s-].*\)?$/i.test(clean)) {
    return { kind: 'duration', text: clean }
  }

  // 2. Main title:
  // e.g. KẾ HOẠCH BÀI DẠY, KẾ HOẠCH DẠY HỌC, GIÁO ÁN BÀI DẠY, GIÁO ÁN, ĐỀ THI, ĐỀ KIỂM TRA
  if (
    /^(?:KẾ HOẠCH BÀI DẠY|KẾ HOẠCH DẠY HỌC|GIÁO ÁN BÀI DẠY|GIÁO ÁN|PHIẾU HỌC TẬP|ĐỀ THI|ĐỀ KIỂM TRA)(?:\s*[:.-].*)?$/i.test(
      clean,
    )
  ) {
    return { kind: 'main-title', text: clean }
  }

  // e.g. BÀI 12: TỪ THÔNG..., Bài 1. Khái niệm..., TÊN BÀI DẠY: ...
  if (/^(?:BÀI|Bài)\s+\d+\s*[:.-]\s*.+$/i.test(clean)) {
    const rest = clean.replace(/^(?:BÀI|Bài)\s+\d+\s*[:.-]\s*/i, '').trim()
    // Disallow long exam exercises starting with "Bài 1: Một vật chuyển động..." or "Bài 1: Cho tam giác..."
    const isExercise = /^(?:Cho|Một|Tìm|Tính|Chứng minh|Hãy|Biết)\b/.test(rest) || rest.length > 110
    if (!isExercise) {
      return { kind: 'main-title', text: clean }
    }
  }
  if (/^(?:TÊN BÀI HỌC|TÊN BÀI DẠY|BÀI HỌC|BÀI DẠY)\s*[:.-]\s*.+$/i.test(clean)) {
    return { kind: 'main-title', text: clean }
  }

  // 3. Sub-title (Môn, Tiết, Chủ đề):
  // e.g. MÔN: VẬT LÝ 11, Môn học: Vật lí 10, TIẾT 10: TỪ THÔNG, CHỦ ĐỀ 3: TỪ TRƯỜNG
  if (/^(?:MÔN|Môn|MÔN HỌC|Môn học)\s*[:.-]\s*.+$/i.test(clean)) {
    return { kind: 'sub-title', text: clean }
  }
  if (/^(?:TIẾT|Tiết)\s+\d+(?:\s*-\s*\d+)?\s*[:.-]?\s*.*$/i.test(clean)) {
    return { kind: 'sub-title', text: clean }
  }
  if (/^(?:CHỦ ĐỀ|Chủ đề)(?:\s+\d+)?\s*[:.-]\s*.+$/i.test(clean)) {
    return { kind: 'sub-title', text: clean }
  }

  return null
}

export async function parseAndConvertToDocxBytes(
  markdownText: string,
  config: Pdf2wFormatConfig,
  abortSignal?: AbortSignal,
): Promise<Uint8Array> {
  let normalized = markdownText.replace(/\\\[([\s\S]*?)\\\]/g, (_m, inner: string) => {
    return `\n$$\n${inner.trim()}\n$$\n`
  })
  normalized = normalized.replace(/\$\$([^\n$]+?)\$\$/g, (_m, inner: string) => {
    return `\n$$\n${inner.trim()}\n$$\n`
  })

  const lines = normalized.split(/\r?\n/)
  const bodyBlocks: string[] = []
  let i = 0
  const n = lines.length

  // Check for Two-Column Header at the beginning of the document (Agency/School on left, National Motto/Year on right)
  const headerParsed = tryParseTwoColumnHeader(lines, 0, config)
  if (headerParsed) {
    bodyBlocks.push(headerParsed.headerXml)
    i = headerParsed.nextIndex
  }

  while (i < n) {
    if (abortSignal?.aborted) {
      throw new DOMException('Chuyển đổi bị hủy', 'AbortError')
    }
    if (i > 0 && i % 25 === 0) {
      await new Promise<void>((r) => setTimeout(r, 0))
    }
    const line = lines[i]!
    const stripped = line.trim()

    if (!stripped) {
      i += 1
      continue
    }

    if (/^(-{3,}|\*{3,}|_{3,})$/.test(stripped)) {
      bodyBlocks.push(
        buildParagraphXml('', {
          bottomBorderHex: 'DDD6FE',
          spaceBeforePt: 4,
          spaceAfterPt: 6,
        }),
      )
      i += 1
      continue
    }

    // Code block ```...```
    if (stripped.startsWith('```')) {
      const codeLines: string[] = []
      i += 1
      while (i < n && !lines[i]!.trim().startsWith('```')) {
        codeLines.push(lines[i]!)
        i += 1
      }
      i += 1
      const codeParagraphs = (codeLines.length > 0 ? codeLines : [''])
        .map((cl) =>
          buildParagraphXml(
            buildTextRunXml(cl || ' ', {
              fontName: 'Consolas',
              fontSizePt: Math.max(9.5, config.fontSizePt - 1.5),
              colorHex: '1E1B4B',
            }),
            { align: 'left', spaceBeforePt: 1, spaceAfterPt: 1, lineSpacing: 1.1 },
          ),
        )
        .join('')
      bodyBlocks.push(
        buildSingleCellBoxXml(codeParagraphs, {
          fillHex: 'F5F3FF',
          boxBorderHex: 'DDD6FE',
        }),
      )
      continue
    }

    // Display Math $$...$$
    if (stripped.startsWith('$$')) {
      let mathLines: string[] = []
      if (stripped.endsWith('$$') && stripped.length > 4) {
        mathLines = [stripped.slice(2, -2).trim()]
        i += 1
      } else {
        const firstPart = stripped.slice(2).trim()
        if (firstPart) mathLines.push(firstPart)
        i += 1
        while (i < n) {
          const cur = lines[i]!.trim()
          if (cur.endsWith('$$')) {
            const lastPart = cur.slice(0, -2).trim()
            if (lastPart) mathLines.push(lastPart)
            i += 1
            break
          }
          mathLines.push(lines[i]!)
          i += 1
        }
      }
      const fullLatex = mathLines.join(' ').trim()
      if (fullLatex) {
        const ommlPara = latexToOmmlXml(fullLatex, true)
        if (ommlPara) {
          bodyBlocks.push(
            buildParagraphXml(ommlPara, {
              align: 'center',
              spaceBeforePt: 6,
              spaceAfterPt: 6,
              lineSpacing: config.lineSpacing,
            }),
          )
        } else {
          bodyBlocks.push(
            buildParagraphXml(
              buildTextRunXml(sanitizePlainText(fullLatex), {
                fontName: config.fontName,
                fontSizePt: config.fontSizePt,
                italic: true,
              }),
              { align: 'center', spaceBeforePt: 6, spaceAfterPt: 6 },
            ),
          )
        }
      }
      continue
    }

    // Markdown Table
    if (stripped.startsWith('|') && stripped.endsWith('|') && stripped.length > 2) {
      const tableLines: string[] = []
      while (i < n && lines[i]!.trim().startsWith('|') && lines[i]!.trim().endsWith('|')) {
        tableLines.push(lines[i]!.trim())
        i += 1
      }
      bodyBlocks.push(buildMarkdownTableXml(tableLines, config))
      continue
    }

    // Blockquote / Callout > ...
    if (stripped.startsWith('>')) {
      const quoteLines: string[] = []
      while (i < n && lines[i]!.trim().startsWith('>')) {
        quoteLines.push(lines[i]!.trim().replace(/^>\s?/, ''))
        i += 1
      }
      const quoteText = quoteLines.join('\n').trim()
      const runs = renderMixedRunsXml(quoteText, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
      })
      const innerP = buildParagraphXml(runs, {
        align: config.textAlign,
        spaceBeforePt: 3,
        spaceAfterPt: 3,
        lineSpacing: config.lineSpacing,
      })
      if (config.calloutBoxes) {
        bodyBlocks.push(
          buildSingleCellBoxXml(innerP, {
            fillHex: 'F3E8FF',
            leftBorderHex: '7C3AED',
          }),
        )
        bodyBlocks.push(buildParagraphXml('', { spaceAfterPt: 3 }))
      } else {
        bodyBlocks.push(
          buildParagraphXml(runs, {
            align: config.textAlign,
            leftIndentCm: 0.8,
            leftBorderHex: '7C3AED',
            spaceBeforePt: 4,
            spaceAfterPt: 4,
            lineSpacing: config.lineSpacing,
          }),
        )
      }
      continue
    }

    // Chat Turn Card (### 🙋 Người dùng / ### 🤖 Trợ lý AI)
    if (
      config.chatCardStyle &&
      (/^#{2,3}\s*🙋\s*Người dùng/i.test(stripped) || /^#{2,3}\s*🤖\s*Trợ lý AI/i.test(stripped))
    ) {
      const isUser = /Người dùng/i.test(stripped)
      const headerLabel = stripped.replace(/^#{1,6}\s*/, '').trim()
      i += 1
      const turnLines: string[] = []
      while (
        i < n &&
        !/^#{2,3}\s*(?:🙋\s*Người dùng|🤖\s*Trợ lý AI)/i.test(lines[i]!.trim()) &&
        !/^(-{3,}|\*{3,}|_{3,})$/.test(lines[i]!.trim())
      ) {
        turnLines.push(lines[i]!)
        i += 1
      }
      const headerP = buildParagraphXml(
        buildTextRunXml(headerLabel, {
          fontName: config.fontName,
          fontSizePt: config.fontSizePt,
          bold: true,
          colorHex: isUser ? '4C1D95' : '1E3A8A',
        }),
        { spaceBeforePt: 2, spaceAfterPt: 4 },
      )
      const contentParagraphs = turnLines
        .filter((tl) => tl.trim().length > 0)
        .map((tl) =>
          buildParagraphXml(
            renderMixedRunsXml(tl.trim(), {
              fontName: config.fontName,
              fontSizePt: config.fontSizePt,
            }),
            {
              align: config.textAlign,
              spaceBeforePt: 2,
              spaceAfterPt: 3,
              lineSpacing: config.lineSpacing,
            },
          ),
        )
        .join('')
      bodyBlocks.push(
        buildSingleCellBoxXml(headerP + contentParagraphs, {
          fillHex: isUser ? 'EDE9FE' : 'F8FAFC',
          leftBorderHex: isUser ? '6D28D9' : '3B82F6',
        }),
      )
      bodyBlocks.push(buildParagraphXml('', { spaceAfterPt: 4 }))
      continue
    }

    // Headings (#, ##, ###, ####)
    const headingMatch = stripped.match(/^(#{1,4})\s+(.*)$/)
    if (headingMatch) {
      const level = headingMatch[1]!.length
      const headingText = headingMatch[2]!.trim()
      const sizeOffsets: Record<number, number> = { 1: 4, 2: 2.5, 3: 1, 4: 0.5 }
      const colorMap: Record<number, string> = {
        1: '4C1D95',
        2: '5B21B6',
        3: '6D28D9',
        4: '3B0764',
      }
      const runs = renderMixedRunsXml(headingText, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt + (sizeOffsets[level] ?? 1),
        bold: true,
        colorHex: config.highlightHeadings ? colorMap[level] : '000000',
      })
      bodyBlocks.push(
        buildParagraphXml(runs, {
          align: 'left',
          spaceBeforePt: level === 1 ? 12 : 8,
          spaceAfterPt: 4,
          lineSpacing: config.lineSpacing,
          bottomBorderHex: level === 1 && config.highlightHeadings ? '7C3AED' : undefined,
        }),
      )
      i += 1
      continue
    }

    // Lesson Title, Subject, Topic, Period, or Educational Document Title
    const lessonMatch = detectLessonTitleOrTopic(stripped)
    if (lessonMatch) {
      const { kind, text } = lessonMatch
      const isMain = kind === 'main-title'
      const isSub = kind === 'sub-title'
      const runs = renderMixedRunsXml(text, {
        fontName: config.fontName,
        fontSizePt: isMain
          ? config.fontSizePt + 2
          : isSub
            ? config.fontSizePt + 0.5
            : config.fontSizePt,
        bold: isMain || isSub,
        italic: kind === 'duration',
        colorHex:
          config.highlightHeadings && (isMain || isSub) ? (isMain ? '4C1D95' : '5B21B6') : '000000',
      })
      bodyBlocks.push(
        buildParagraphXml(runs, {
          align: 'center',
          spaceBeforePt: isMain ? 6 : 3,
          spaceAfterPt: isMain ? 4 : 2,
          lineSpacing: config.lineSpacing,
        }),
      )
      i += 1
      continue
    }

    // Exam Part Header (PHẦN I..., PHẦN II...)
    if (/^PHẦN\s+[IVX0-9]+[.:]/i.test(stripped)) {
      const runs = renderMixedRunsXml(stripped, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt + 0.5,
        bold: true,
        colorHex: config.highlightHeadings ? '4C1D95' : '000000',
      })
      bodyBlocks.push(
        buildParagraphXml(runs, {
          align: 'left',
          spaceBeforePt: 10,
          spaceAfterPt: 4,
          lineSpacing: config.lineSpacing,
        }),
      )
      i += 1
      continue
    }

    // Exam Question (Câu 1:, Câu 2., Bài 1:)
    const questionMatch = stripped.match(/^((?:Câu|Bài)\s+\d+\s*[.:])\s*(.*)$/i)
    if (questionMatch) {
      const qLabel = questionMatch[1]!
      const qRest = questionMatch[2]!
      const labelRun = buildTextRunXml(qLabel + ' ', {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
        bold: true,
        colorHex: config.highlightHeadings ? '5B21B6' : '000000',
      })
      const restRuns = renderMixedRunsXml(qRest, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
      })
      bodyBlocks.push(
        buildParagraphXml(labelRun + restRuns, {
          align: config.textAlign,
          spaceBeforePt: 6,
          spaceAfterPt: 3,
          lineSpacing: config.lineSpacing,
        }),
      )
      i += 1
      continue
    }

    // Bullet list (-, *, +)
    const bulletMatch = line.match(/^(\s*)[-*+]\s+(.*)$/)
    if (bulletMatch) {
      const indentSpaces = bulletMatch[1]!.length
      const itemText = bulletMatch[2]!.trim()
      const level = Math.min(Math.floor(indentSpaces / 2), 3)
      const bulletChar = level === 0 ? '• ' : level === 1 ? '◦ ' : '▪ '
      const bRun = buildTextRunXml(bulletChar, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
        bold: true,
        colorHex: config.highlightHeadings ? '6D28D9' : '000000',
      })
      const itemRuns = renderMixedRunsXml(itemText, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
      })
      bodyBlocks.push(
        buildParagraphXml(bRun + itemRuns, {
          align: config.textAlign,
          leftIndentCm: 0.6 * (level + 1),
          firstLineIndentCm: -0.35,
          spaceBeforePt: 2,
          spaceAfterPt: 2,
          lineSpacing: config.lineSpacing,
        }),
      )
      i += 1
      continue
    }

    // Hierarchical Outline Headings (I., II., 1., 2., a., b., 1.1.)
    const hHeading = detectHierarchicalHeading(stripped)
    if (hHeading) {
      const { level, fullText } = hHeading
      // All outline headings (I., 1., a)) stay flush with content margin (leftIndentCm: 0)
      // so heading lines like "a) ..." do not wrap unnecessarily, matching target layout.
      const spaceBeforeMap: Record<number, number> = { 1: 8, 2: 6, 3: 4 }
      const spaceAfterMap: Record<number, number> = { 1: 4, 2: 3, 3: 2 }
      const colorMap: Record<number, string> = {
        1: '4C1D95',
        2: '5B21B6',
        3: '6D28D9',
      }

      const runs = renderMixedRunsXml(fullText, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
        bold: true,
        colorHex: config.highlightHeadings ? colorMap[level] : '000000',
      })

      bodyBlocks.push(
        buildParagraphXml(runs, {
          align: 'left',
          leftIndentCm: 0,
          spaceBeforePt: spaceBeforeMap[level],
          spaceAfterPt: spaceAfterMap[level],
          lineSpacing: config.lineSpacing,
        }),
      )
      i += 1
      continue
    }

    // Numbered list (1., 2., a), b))
    const numMatch = line.match(/^(\s*)(\d+\.|[a-zA-Z]\))\s+(.*)$/)
    if (numMatch) {
      const indentSpaces = numMatch[1]!.length
      const marker = numMatch[2]!
      const itemText = numMatch[3]!.trim()
      const level = Math.min(Math.floor(indentSpaces / 2), 3)
      const mRun = buildTextRunXml(`${marker} `, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
        bold: true,
        colorHex: config.highlightHeadings ? '5B21B6' : '000000',
      })
      const itemRuns = renderMixedRunsXml(itemText, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
      })
      bodyBlocks.push(
        buildParagraphXml(mRun + itemRuns, {
          align: config.textAlign,
          leftIndentCm: 0.6 * (level + 1),
          firstLineIndentCm: -0.45,
          spaceBeforePt: 2,
          spaceAfterPt: 2,
          lineSpacing: config.lineSpacing,
        }),
      )
      i += 1
      continue
    }

    // Regular paragraph
    // Body paragraphs beneath headings use a standard first-line indent of ~0.5 inch (1.27 cm / 720 twips)
    // Subsequent lines return to content margin.
    const isDateLine = /^(?:[A-ZÀ-Ỹa-zà-ỹ\s]+,?\s+)?ngày\s+\d+\s+tháng\s+\d+\s+năm\s+\d+/i.test(
      stripped,
    )
    const isSignatureLine =
      /^(?:GIÁO VIÊN|HIỆU TRƯỞNG|TỔ TRƯỞNG|NGƯỜI SOẠN|NGƯỜI RA ĐỀ|XÁC NHẬN)\b/i.test(stripped)

    const runs = renderMixedRunsXml(stripped, {
      fontName: config.fontName,
      fontSizePt: config.fontSizePt,
    })

    if (isDateLine) {
      bodyBlocks.push(
        buildParagraphXml(runs, {
          align: 'right',
          spaceBeforePt: 6,
          spaceAfterPt: 2,
          lineSpacing: config.lineSpacing,
        }),
      )
    } else if (isSignatureLine) {
      bodyBlocks.push(
        buildParagraphXml(runs, {
          align: 'center',
          spaceBeforePt: 4,
          spaceAfterPt: 2,
          lineSpacing: config.lineSpacing,
        }),
      )
    } else {
      bodyBlocks.push(
        buildParagraphXml(runs, {
          align: config.textAlign,
          leftIndentCm: 0,
          firstLineIndentCm: 1.27, // 0.5 inch (720 twips)
          spaceBeforePt: 2,
          spaceAfterPt: 4,
          lineSpacing: config.lineSpacing,
        }),
      )
    }
    i += 1
  }

  return packageDocxFromBodyXml(bodyBlocks.join('\n'), config, [], abortSignal)
}

// ============================================================================
// 3. EXAM PDF -> WORD (.DOCX) BUILDER (WITH DATA TABLES, OMML & DIAGRAMS)
// ============================================================================

function base64ToUint8Array(b64: string): Uint8Array {
  const bin = atob(b64)
  const arr = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) {
    arr[i] = bin.charCodeAt(i)
  }
  return arr
}

function buildInlineDrawingRunXml(
  relId: string,
  docPrId: number,
  widthCm: number,
  heightCm: number,
): string {
  const cx = Math.max(100000, Math.round(widthCm * 360000))
  const cy = Math.max(100000, Math.round(heightCm * 360000))
  return `<w:r>
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="${cx}" cy="${cy}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        <wp:docPr id="${docPrId}" name="Diagram_${docPrId}"/>
        <wp:cNvGraphicFramePr>
          <a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
        </wp:cNvGraphicFramePr>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:nvPicPr>
                <pic:cNvPr id="${docPrId}" name="Diagram_${docPrId}.png"/>
                <pic:cNvPicPr/>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip r:embed="${relId}"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm>
                  <a:off x="0" y="0"/>
                  <a:ext cx="${cx}" cy="${cy}"/>
                </a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>`
}

function renderMcqOptionsXml(
  options: string[],
  config: Pdf2wFormatConfig,
  availableWidthCm = 17.0,
): string {
  if (!options || options.length === 0) return ''
  const labels = ['A.', 'B.', 'C.', 'D.']
  const padded = [...options]
  while (padded.length < 4) padded.push('')

  const maxLen = Math.max(...padded.map((o) => o.trim().length))
  const hasTallMath = padded.some((o) => /\\frac|\\dfrac|\\int|\\sum/.test(o))
  const lineSpacing = hasTallMath ? Math.max(config.lineSpacing, 1.35) : config.lineSpacing
  const spaceAfterPt = hasTallMath ? 6 : 3
  const step4 = availableWidthCm / 4.0
  const step2 = availableWidthCm / 2.0

  const makeOptXml = (idx: number, withTab: boolean): string => {
    const lblRun = buildTextRunXml(`${labels[idx]} `, {
      fontName: config.fontName,
      fontSizePt: config.fontSizePt,
      bold: true,
    })
    const optRuns = renderMixedRunsXml(padded[idx]!.trim(), {
      fontName: config.fontName,
      fontSizePt: config.fontSizePt,
    })
    const tabRun = withTab
      ? buildTextRunXml('\t', { fontName: config.fontName, fontSizePt: config.fontSizePt })
      : ''
    return lblRun + optRuns + tabRun
  }

  if (maxLen <= 15 && availableWidthCm >= 12.0) {
    // 1 line (4 columns)
    const runs =
      makeOptXml(0, true) + makeOptXml(1, true) + makeOptXml(2, true) + makeOptXml(3, false)
    return buildParagraphXml(runs, {
      align: 'left',
      tabStopsCm: [step4, step4 * 2, step4 * 3],
      spaceBeforePt: 2,
      spaceAfterPt,
      lineSpacing,
    })
  } else if (maxLen <= 38 && availableWidthCm >= 10.0) {
    // 2 lines (2 columns)
    const row1 = buildParagraphXml(makeOptXml(0, true) + makeOptXml(1, false), {
      align: 'left',
      tabStopsCm: [step2],
      spaceBeforePt: 2,
      spaceAfterPt,
      lineSpacing,
    })
    const row2 = buildParagraphXml(makeOptXml(2, true) + makeOptXml(3, false), {
      align: 'left',
      tabStopsCm: [step2],
      spaceBeforePt: 2,
      spaceAfterPt,
      lineSpacing,
    })
    return row1 + '\n' + row2
  } else {
    // 4 lines (1 per line)
    return [0, 1, 2, 3]
      .map((idx) =>
        buildParagraphXml(makeOptXml(idx, false), {
          align: config.textAlign,
          leftIndentCm: 0.5,
          spaceBeforePt: 2,
          spaceAfterPt,
          lineSpacing,
        }),
      )
      .join('\n')
  }
}

function renderTrueFalseStatementsXml(subStatements: string[], config: Pdf2wFormatConfig): string {
  if (!subStatements || subStatements.length === 0) return ''
  const labels = ['a)', 'b)', 'c)', 'd)']

  const headerCells = [
    { text: 'Mệnh đề', w: 7200 },
    { text: 'Đúng', w: 1050 },
    { text: 'Sai', w: 1050 },
  ]
    .map((h) => {
      const pXml = buildParagraphXml(
        buildTextRunXml(h.text, {
          fontName: config.fontName,
          fontSizePt: config.fontSizePt,
          bold: true,
          colorHex: '5B21B6',
        }),
        { align: 'center', spaceBeforePt: 2, spaceAfterPt: 2 },
      )
      return `<w:tc>
        <w:tcPr>
          <w:tcW w:w="${h.w}" w:type="dxa"/>
          <w:vAlign w:val="center"/>
          <w:shd w:val="clear" w:color="auto" w:fill="EDE9FE"/>
        </w:tcPr>
        ${pXml}
      </w:tc>`
    })
    .join('')

  const bodyRows = subStatements
    .slice(0, 4)
    .map((stmt, idx) => {
      let cleanStmt = stmt.trim().replace(/^[a-dA-D][).]\s*/, '')
      if (!cleanStmt) cleanStmt = stmt.trim()
      const lblRun = buildTextRunXml(`${labels[idx] ?? `${idx + 1})`} `, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
        bold: true,
      })
      const stmtRuns = renderMixedRunsXml(cleanStmt, {
        fontName: config.fontName,
        fontSizePt: config.fontSizePt,
      })
      const firstCellP = buildParagraphXml(lblRun + stmtRuns, {
        align: config.textAlign,
        spaceBeforePt: 3,
        spaceAfterPt: 3,
        lineSpacing: config.lineSpacing,
      })
      const emptyCellP = buildParagraphXml('', { align: 'center', spaceAfterPt: 2 })
      return `<w:tr>
        <w:tc><w:tcPr><w:tcW w:w="7200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${firstCellP}</w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1050" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${emptyCellP}</w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1050" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${emptyCellP}</w:tc>
      </w:tr>`
    })
    .join('')

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="C4B5FD"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="DDD6FE"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="DDD6FE"/>
      </w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="80" w:type="dxa"/>
        <w:bottom w:w="80" w:type="dxa"/>
        <w:left w:w="140" w:type="dxa"/>
        <w:right w:w="140" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    <w:tblGrid>
      <w:gridCol w:w="7200"/>
      <w:gridCol w:w="1050"/>
      <w:gridCol w:w="1050"/>
    </w:tblGrid>
    <w:tr>${headerCells}</w:tr>
    ${bodyRows}
  </w:tbl>
  ${buildParagraphXml('', { spaceAfterPt: 4 })}`
}

function renderEditableDataTableXml(
  dataTable: Pdf2wDataTable | null | undefined,
  config: Pdf2wFormatConfig,
): string {
  if (!dataTable || !Array.isArray(dataTable.rows) || dataTable.rows.length === 0) return ''

  const blocks: string[] = []
  if (dataTable.caption && dataTable.caption.trim()) {
    blocks.push(
      buildParagraphXml(
        renderMixedRunsXml(dataTable.caption.trim(), {
          fontName: config.fontName,
          fontSizePt: Math.max(9.5, config.fontSizePt - 0.5),
          bold: true,
          italic: true,
        }),
        { align: 'center', spaceBeforePt: 4, spaceAfterPt: 3 },
      ),
    )
  }

  const numRows = dataTable.rows.length
  let maxCols = 0
  for (const row of dataTable.rows) {
    const rowCols = row.reduce((sum, cell) => sum + Math.max(1, cell.colspan || 1), 0)
    if (rowCols > maxCols) maxCols = rowCols
  }
  if (maxCols === 0) return ''

  const colWidthTwips = Math.floor(9000 / maxCols)
  const gridCols = Array.from({ length: maxCols })
    .map(() => `<w:gridCol w:w="${colWidthTwips}"/>`)
    .join('')

  // Track rowspan continuations across the 2D grid
  type GridSlot =
    | {
        kind: 'origin'
        text: string
        colspan: number
        rowspan: number
        isHeader: boolean
        align: 'left' | 'center' | 'right'
      }
    | { kind: 'vmerge-continue'; colspan: number; isHeader: boolean }
    | { kind: 'covered-by-colspan' }

  const grid: Array<Array<GridSlot | null>> = Array.from({ length: numRows }, () =>
    Array.from({ length: maxCols }, () => null),
  )

  for (let rIdx = 0; rIdx < numRows; rIdx++) {
    const rowCells = dataTable.rows[rIdx]!
    let cCursor = 0
    for (const cell of rowCells) {
      while (cCursor < maxCols && grid[rIdx]![cCursor] !== null) {
        cCursor += 1
      }
      if (cCursor >= maxCols) break

      const rs = Math.max(1, Math.min(cell.rowspan || 1, numRows - rIdx))
      const cs = Math.max(1, Math.min(cell.colspan || 1, maxCols - cCursor))
      const align =
        cell.align === 'left' || cell.align === 'right' || cell.align === 'center'
          ? cell.align
          : 'center'

      grid[rIdx]![cCursor] = {
        kind: 'origin',
        text: cell.text || '',
        colspan: cs,
        rowspan: rs,
        isHeader: Boolean(cell.is_header),
        align,
      }

      for (let dc = 1; dc < cs; dc++) {
        grid[rIdx]![cCursor + dc] = { kind: 'covered-by-colspan' }
      }
      for (let dr = 1; dr < rs; dr++) {
        grid[rIdx + dr]![cCursor] = {
          kind: 'vmerge-continue',
          colspan: cs,
          isHeader: Boolean(cell.is_header),
        }
        for (let dc = 1; dc < cs; dc++) {
          grid[rIdx + dr]![cCursor + dc] = { kind: 'covered-by-colspan' }
        }
      }
      cCursor += cs
    }
  }

  const rowsXml = grid
    .map((rowSlots) => {
      const cellsXml: string[] = []
      for (let c = 0; c < maxCols; c++) {
        const slot = rowSlots[c]
        if (slot?.kind === 'covered-by-colspan') continue
        if (!slot) {
          cellsXml.push(
            `<w:tc><w:tcPr><w:tcW w:w="${colWidthTwips}" w:type="dxa"/></w:tcPr>${buildParagraphXml('', { spaceAfterPt: 1 })}</w:tc>`,
          )
          continue
        }
        if (slot.kind === 'vmerge-continue') {
          const gridSpanXml = slot.colspan > 1 ? `<w:gridSpan w:val="${slot.colspan}"/>` : ''
          const shdXml = slot.isHeader
            ? '<w:shd w:val="clear" w:color="auto" w:fill="F3E8FF"/>'
            : ''
          cellsXml.push(
            `<w:tc><w:tcPr><w:tcW w:w="${colWidthTwips * slot.colspan}" w:type="dxa"/>${gridSpanXml}<w:vMerge/>${shdXml}</w:tcPr>${buildParagraphXml('', { spaceAfterPt: 1 })}</w:tc>`,
          )
          continue
        }
        // Origin slot
        const gridSpanXml = slot.colspan > 1 ? `<w:gridSpan w:val="${slot.colspan}"/>` : ''
        const vMergeXml = slot.rowspan > 1 ? '<w:vMerge w:val="restart"/>' : ''
        const shdXml = slot.isHeader ? '<w:shd w:val="clear" w:color="auto" w:fill="F3E8FF"/>' : ''
        const lines = (slot.text || '').split(/\r?\n/)
        const cellParagraphs = (lines.length > 0 ? lines : [''])
          .map((lineText) =>
            buildParagraphXml(
              renderMixedRunsXml(lineText.trim(), {
                fontName: config.fontName,
                fontSizePt: Math.max(9.5, config.fontSizePt - 0.5),
                bold: slot.isHeader,
              }),
              {
                align: slot.align,
                spaceBeforePt: 2,
                spaceAfterPt: 2,
                lineSpacing: 1.1,
              },
            ),
          )
          .join('')

        cellsXml.push(
          `<w:tc>
            <w:tcPr>
              <w:tcW w:w="${colWidthTwips * slot.colspan}" w:type="dxa"/>
              ${gridSpanXml}
              ${vMergeXml}
              <w:vAlign w:val="center"/>
              ${shdXml}
            </w:tcPr>
            ${cellParagraphs}
          </w:tc>`,
        )
      }
      return `<w:tr>${cellsXml.join('')}</w:tr>`
    })
    .join('')

  blocks.push(`<w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:jc w:val="center"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="64748B"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="64748B"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="64748B"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="64748B"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>
      </w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="70" w:type="dxa"/>
        <w:bottom w:w="70" w:type="dxa"/>
        <w:left w:w="110" w:type="dxa"/>
        <w:right w:w="110" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    <w:tblGrid>${gridCols}</w:tblGrid>
    ${rowsXml}
  </w:tbl>`)
  blocks.push(buildParagraphXml('', { spaceAfterPt: 3 }))

  return blocks.join('\n')
}

export async function buildExamDocxBytes(
  pagesData: Pdf2wPageExtraction[],
  config: Pdf2wFormatConfig,
  abortSignal?: AbortSignal,
): Promise<Uint8Array> {
  const yieldUi = () => new Promise<void>((r) => setTimeout(r, 0))
  const bodyBlocks: string[] = []
  const mediaFiles: Array<{ id: string; fileName: string; bytes: Uint8Array }> = []
  let headerRendered = false
  const seenSections = new Set<string>()
  let imageCounter = 1

  const renderStemParagraphsXml = (q: Pdf2wQuestionItem): string => {
    const qLabel = (q.question_label || '').trim()
    let stem = (q.stem_text || '').trim()
    if (qLabel && stem.toLowerCase().startsWith(qLabel.toLowerCase())) {
      stem = stem
        .slice(qLabel.length)
        .replace(/^[.:]\s*/, '')
        .trim()
    }
    const stemLines = stem.split(/\r?\n/).filter((l) => l.trim().length > 0)
    if (stemLines.length === 0) stemLines.push('')

    return stemLines
      .map((lineText, idx) => {
        const prefixRun =
          idx === 0 && qLabel
            ? buildTextRunXml(
                qLabel.endsWith(':') || qLabel.endsWith('.') ? `${qLabel} ` : `${qLabel}. `,
                {
                  fontName: config.fontName,
                  fontSizePt: config.fontSizePt,
                  bold: true,
                  colorHex: config.highlightHeadings ? '1E3A8A' : '000000',
                },
              )
            : ''
        const lineRuns = renderMixedRunsXml(lineText.trim(), {
          fontName: config.fontName,
          fontSizePt: config.fontSizePt,
        })
        return buildParagraphXml(prefixRun + lineRuns, {
          align: config.textAlign,
          spaceBeforePt: idx === 0 ? 6 : 2,
          spaceAfterPt: 3,
          lineSpacing: config.lineSpacing,
        })
      })
      .join('\n')
  }

  for (let pageIdx = 0; pageIdx < pagesData.length; pageIdx++) {
    if (abortSignal?.aborted) {
      throw new DOMException('Chuyển đổi bị hủy', 'AbortError')
    }
    if (pageIdx > 0) await yieldUi()
    const page = pagesData[pageIdx]
    // 1. Exam Header on first page
    if (page.header_lines && page.header_lines.length > 0 && !headerRendered) {
      for (const hLine of page.header_lines) {
        if (!hLine.trim()) continue
        bodyBlocks.push(
          buildParagraphXml(
            renderMixedRunsXml(hLine.trim(), {
              fontName: config.fontName,
              fontSizePt: config.fontSizePt,
              bold: true,
            }),
            { align: 'center', spaceBeforePt: 1, spaceAfterPt: 2 },
          ),
        )
      }
      bodyBlocks.push(
        buildParagraphXml(
          buildTextRunXml('───────────────────────────', {
            fontName: config.fontName,
            fontSizePt: 10,
            colorHex: '6B7280',
          }),
          { align: 'center', spaceBeforePt: 2, spaceAfterPt: 8 },
        ),
      )
      headerRendered = true
    }

    // 2. Section Headers
    for (const sec of page.section_headers || []) {
      const secClean = sec.trim()
      if (secClean && !seenSections.has(secClean)) {
        seenSections.add(secClean)
        bodyBlocks.push(
          buildParagraphXml(
            renderMixedRunsXml(secClean, {
              fontName: config.fontName,
              fontSizePt: config.fontSizePt,
              bold: true,
              colorHex: config.highlightHeadings ? '1E3A8A' : '000000',
            }),
            { align: 'left', spaceBeforePt: 8, spaceAfterPt: 4 },
          ),
        )
      }
    }

    // 3. Questions
    const questions = page.questions || []
    for (let qIdx = 0; qIdx < questions.length; qIdx++) {
      if (abortSignal?.aborted) {
        throw new DOMException('Chuyển đổi bị hủy', 'AbortError')
      }
      if (qIdx > 0 && qIdx % 3 === 0) await yieldUi()
      const q = questions[qIdx]
      let croppedRelId: string | null = null
      let imgWidthCm = 5.2
      let imgHeightCm = 3.8
      let docPrId = imageCounter

      if (q.has_image && q.cropped_image_base64) {
        const relId = `rIdImg${imageCounter}`
        const fileName = `image${imageCounter}.png`
        const bytes = base64ToUint8Array(q.cropped_image_base64)
        mediaFiles.push({ id: relId, fileName, bytes })
        croppedRelId = relId
        docPrId = imageCounter
        imageCounter += 1

        const wPx = q.cropped_image_width || 400
        const hPx = q.cropped_image_height || 300
        const maxW = q.image_position === 'RIGHT' ? 5.2 : 8.5
        imgWidthCm = Math.min(maxW, Math.max(2.6, (wPx / 300) * 2.54))
        imgHeightCm = Math.max(1.5, imgWidthCm * (hPx / Math.max(1, wPx)))
      }

      const stemXml = renderStemParagraphsXml(q)
      const dataTableXml = renderEditableDataTableXml(q.data_table, config)

      if (croppedRelId && q.image_position === 'RIGHT') {
        const drawingRun = buildInlineDrawingRunXml(croppedRelId, docPrId, imgWidthCm, imgHeightCm)
        const rightCellP = buildParagraphXml(drawingRun, {
          align: 'center',
          spaceBeforePt: 2,
          spaceAfterPt: 2,
        })
        bodyBlocks.push(`<w:tbl>
          <w:tblPr>
            <w:tblW w:w="5000" w:type="pct"/>
            <w:tblBorders>
              <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
              <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
              <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
              <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
              <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
              <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            </w:tblBorders>
          </w:tblPr>
          <w:tblGrid>
            <w:gridCol w:w="6300"/>
            <w:gridCol w:w="3000"/>
          </w:tblGrid>
          <w:tr>
            <w:tc><w:tcPr><w:tcW w:w="6300" w:type="dxa"/></w:tcPr>${stemXml}${dataTableXml}</w:tc>
            <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${rightCellP}</w:tc>
          </w:tr>
        </w:tbl>`)
      } else {
        bodyBlocks.push(stemXml)
        if (dataTableXml) bodyBlocks.push(dataTableXml)
        if (croppedRelId) {
          const drawingRun = buildInlineDrawingRunXml(
            croppedRelId,
            docPrId,
            imgWidthCm,
            imgHeightCm,
          )
          bodyBlocks.push(
            buildParagraphXml(drawingRun, {
              align: 'center',
              spaceBeforePt: 4,
              spaceAfterPt: 4,
            }),
          )
        }
      }

      if (q.part_type === 'PART_1' && q.options && q.options.length > 0) {
        bodyBlocks.push(renderMcqOptionsXml(q.options, config, 17.0))
      } else if (q.part_type === 'PART_2' && q.sub_statements && q.sub_statements.length > 0) {
        bodyBlocks.push(renderTrueFalseStatementsXml(q.sub_statements, config))
      } else if (q.part_type === 'PART_3') {
        const ansLabel = buildTextRunXml('Đáp án: ', {
          fontName: config.fontName,
          fontSizePt: config.fontSizePt,
          bold: true,
          italic: true,
          colorHex: '4B5563',
        })
        const ansDots = buildTextRunXml('....................', {
          fontName: config.fontName,
          fontSizePt: config.fontSizePt,
        })
        bodyBlocks.push(
          buildParagraphXml(ansLabel + ansDots, {
            align: 'left',
            spaceBeforePt: 2,
            spaceAfterPt: 6,
          }),
        )
      }
    }
  }

  return packageDocxFromBodyXml(bodyBlocks.join('\n'), config, mediaFiles, abortSignal)
}

// ============================================================================
// 4. OOXML (.DOCX) ARCHIVE PACKAGER
// ============================================================================

async function packageDocxFromBodyXml(
  bodyInnerXml: string,
  config: Pdf2wFormatConfig,
  mediaFiles: Array<{ id: string; fileName: string; bytes: Uint8Array }>,
  abortSignal?: AbortSignal,
): Promise<Uint8Array> {
  const zip = new JSZip()

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  ${
    config.pageNumbers
      ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
      : ''
  }
</Types>`

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`

  const mediaRels = mediaFiles
    .map(
      (m) =>
        `<Relationship Id="${m.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.fileName}"/>`,
    )
    .join('\n  ')

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  ${
    config.pageNumbers
      ? '<Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
      : ''
  }
  ${mediaRels}
</Relationships>`

  const halfPt = Math.round(config.fontSizePt * 2)
  const lineTwips = Math.round(config.lineSpacing * 240)
  const fontAttr = escapeXmlAttr(config.fontName)

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="${fontAttr}" w:hAnsi="${fontAttr}" w:cs="${fontAttr}" w:eastAsia="${fontAttr}"/>
        <w:sz w:val="${halfPt}"/>
        <w:szCs w:val="${halfPt}"/>
        <w:lang w:val="vi-VN" w:eastAsia="vi-VN" w:bidi="ar-SA"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="80" w:line="${lineTwips}" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
</w:styles>`

  const settingsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:zoom w:percent="100"/>
  <m:mathPr>
    <m:mathFont m:val="Cambria Math"/>
    <m:brkBin m:val="before"/>
    <m:brkBinSub m:val="--"/>
    <m:smallFrac m:val="0"/>
    <m:dispDef/>
    <m:lMargin m:val="0"/>
    <m:rMargin m:val="0"/>
    <m:defJc m:val="centerGroup"/>
    <m:wrapIndent m:val="1440"/>
    <m:intLim m:val="undOvr"/>
    <m:naryLim m:val="undOvr"/>
  </m:mathPr>
</w:settings>`

  if (config.pageNumbers) {
    const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:rFonts w:ascii="${fontAttr}" w:hAnsi="${fontAttr}"/><w:sz w:val="18"/><w:color w:val="6B7280"/></w:rPr><w:t xml:space="preserve">Trang </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:rPr><w:sz w:val="18"/><w:color w:val="6B7280"/></w:rPr><w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:rFonts w:ascii="${fontAttr}" w:hAnsi="${fontAttr}"/><w:sz w:val="18"/><w:color w:val="6B7280"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:rPr><w:sz w:val="18"/><w:color w:val="6B7280"/></w:rPr><w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:p>
</w:ftr>`
    zip.file('word/footer1.xml', footerXml)
  }

  for (const media of mediaFiles) {
    zip.file(`word/media/${media.fileName}`, media.bytes)
  }

  const topBottomTwips = Math.round(config.marginTopBottomCm * 567)
  const leftRightTwips = Math.round(config.marginLeftRightCm * 567)
  const footerRefXml = config.pageNumbers
    ? '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
    : ''

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${bodyInnerXml || buildParagraphXml('')}
    <w:sectPr>
      ${footerRefXml}
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="${topBottomTwips}" w:right="${leftRightTwips}" w:bottom="${topBottomTwips}" w:left="${leftRightTwips}" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`

  zip.file('[Content_Types].xml', contentTypesXml)
  zip.file('_rels/.rels', rootRelsXml)
  zip.file('word/_rels/document.xml.rels', docRelsXml)
  zip.file('word/styles.xml', stylesXml)
  zip.file('word/settings.xml', settingsXml)
  zip.file('word/document.xml', documentXml)

  if (abortSignal?.aborted) {
    throw new DOMException('Chuyển đổi bị hủy', 'AbortError')
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

// ============================================================================
// 5. REACT COMPONENT: Pdf2wModule
// ============================================================================

export interface Pdf2wModuleProps {
  onOpenDocxPath: (path: string) => void
  onRevealPath: (path: string) => void
  onOpenAiSettings: () => void
}

export function Pdf2wModule({ onOpenDocxPath, onRevealPath, onOpenAiSettings }: Pdf2wModuleProps) {
  const [activeTab, setActiveTab] = useState<'chat' | 'pdf'>('pdf')

  // Shared Google Gemini AI config from DTOffice Settings
  const [geminiConfigured, setGeminiConfigured] = useState<boolean>(false)
  const [availableModels, setAvailableModels] = useState<string[]>([])
  const [geminiModel, setGeminiModel] = useState<string>('')
  const modelManuallyPickedRef = useRef<boolean>(false)
  const [pdfEngineMode, setPdfEngineMode] = useState<'local' | 'cloud'>('local')

  // Formatting settings initialized from DTOffice Editor Defaults (LocalStorage)
  const initialEditorPrefs = useMemo(() => resolveEditorDefaultPrefs(), [])
  const [fontName, setFontName] = useState<string>(initialEditorPrefs.defaultFont)
  const [fontSizePt, setFontSizePt] = useState<number>(initialEditorPrefs.defaultFontSize)
  const [textAlign, setTextAlign] = useState<'left' | 'right' | 'center' | 'justify'>(
    initialEditorPrefs.defaultAlign,
  )
  const [lineSpacing, setLineSpacing] = useState<number>(initialEditorPrefs.defaultLineSpacing)
  const [marginPreset, setMarginPreset] = useState<string>('Chuẩn Đề Thi (1.5cm - 1.8cm)')

  const [highlightHeadings, setHighlightHeadings] = useState<boolean>(true)
  const [calloutBoxes, setCalloutBoxes] = useState<boolean>(true)
  const [zebraTables, setZebraTables] = useState<boolean>(true)
  const [pageNumbers, setPageNumbers] = useState<boolean>(true)
  const [chatCardStyle, setChatCardStyle] = useState<boolean>(true)

  // Output filename & directory
  const [outputFileName, setOutputFileName] = useState<string>('De_Thi_Word_Chuan')
  const [saveDir, setSaveDir] = useState<string>('')
  const [lastCreatedPath, setLastCreatedPath] = useState<string | null>(null)

  // Tab 1: Chat / Text state
  const [chatSessions, setChatSessions] = useState<Pdf2wChatSession[]>([])
  const [selectedSessionIdx, setSelectedSessionIdx] = useState<number>(0)
  const [markdownInput, setMarkdownInput] = useState<string>(SAMPLE_PHYSICS_CHAT)

  // Tab 2: PDF Exam state
  const [recentPdfs, setRecentPdfs] = useState<Pdf2wRecentPdf[]>([])
  const [selectedRecentPdfIdx, setSelectedRecentPdfIdx] = useState<number>(0)
  const [selectedPdfPath, setSelectedPdfPath] = useState<string | null>(null)
  const [isDraggingPdf, setIsDraggingPdf] = useState<boolean>(false)
  const pdfDropBusyRef = useRef<boolean>(false)
  const [pagesByIndex, setPagesByIndex] = useState<Record<number, Pdf2wPageExtraction>>({})
  const [failedPages, setFailedPages] = useState<Pdf2wFailedPage[]>([])
  const [retryingPageIndex, setRetryingPageIndex] = useState<number | null>(null)

  // Processing / Progress state
  const [isConverting, setIsConverting] = useState<boolean>(false)
  const [progressPercent, setProgressPercent] = useState<number>(0)
  const [statusMessage, setStatusMessage] = useState<string>(
    'Sẵn sàng! Sử dụng chung cấu hình Google Gemini AI từ Cài đặt DTOffice.',
  )
  const [statusTone, setStatusTone] = useState<'info' | 'success' | 'error'>('info')
  const abortControllerRef = useRef<AbortController | null>(null)

  const refreshSharedAiSettings = useCallback(async () => {
    try {
      const cfg = await window.aiOffice.pdf2wGetConfig()
      setGeminiConfigured(cfg.hasApiKey)
      setAvailableModels(cfg.models)
      if (!modelManuallyPickedRef.current) {
        setGeminiModel(cfg.selectedModel || cfg.defaultModel)
      } else {
        setGeminiModel((cur) => (cur ? cur : cfg.selectedModel || cfg.defaultModel))
      }
    } catch {
      // ignore
    }
  }, [])

  const refreshSessions = useCallback(async () => {
    try {
      const list = await window.aiOffice.pdf2wListChatSessions()
      setChatSessions(list)
      setSelectedSessionIdx(0)
    } catch {
      // ignore
    }
  }, [])

  const refreshRecentPdfs = useCallback(async () => {
    try {
      const list = await window.aiOffice.pdf2wListRecentPdfs()
      setRecentPdfs(list)
      setSelectedRecentPdfIdx(0)
    } catch {
      // ignore
    }
  }, [])

  useEffect(() => {
    void refreshSharedAiSettings()
    void refreshSessions()
    void refreshRecentPdfs()
    void window.aiOffice.getDefaultSaveDir().then((dir) => {
      if (dir) setSaveDir(dir)
    })

    const unsubAi = window.aiOffice.onAiSettingsChanged(() => {
      void refreshSharedAiSettings()
    })
    const unsubProgress = window.aiOffice.onPdf2wProgress((ev: Pdf2wProgressEvent) => {
      const pct = ev.totalPages > 0 ? Math.round(((ev.pageIndex - 0.3) / ev.totalPages) * 100) : 50
      setProgressPercent(Math.max(10, Math.min(92, pct)))
      setStatusMessage(ev.message)
      setStatusTone('info')
    })

    return () => {
      unsubAi()
      unsubProgress()
    }
  }, [refreshSharedAiSettings, refreshSessions, refreshRecentPdfs])

  const buildFormatConfig = useCallback((): Pdf2wFormatConfig => {
    let marginTopBottomCm = 1.5
    let marginLeftRightCm = 1.8
    if (marginPreset.startsWith('Chuẩn (2.0cm')) {
      marginTopBottomCm = 2.0
      marginLeftRightCm = 2.5
    } else if (marginPreset.startsWith('Rộng')) {
      marginTopBottomCm = 2.54
      marginLeftRightCm = 3.0
    }
    return {
      fontName,
      fontSizePt,
      textAlign,
      lineSpacing,
      marginTopBottomCm,
      marginLeftRightCm,
      highlightHeadings,
      calloutBoxes,
      zebraTables,
      pageNumbers,
      chatCardStyle,
    }
  }, [
    fontName,
    fontSizePt,
    textAlign,
    lineSpacing,
    marginPreset,
    highlightHeadings,
    calloutBoxes,
    zebraTables,
    pageNumbers,
    chatCardStyle,
  ])

  const handleLoadSelectedSession = async () => {
    const session = chatSessions[selectedSessionIdx]
    if (!session) return
    const res = await window.aiOffice.pdf2wGetChatMarkdown(session)
    if (res.ok && res.markdown) {
      setMarkdownInput(res.markdown)
      const safeName = session.title.replace(/[^a-zA-Z0-9_\-\u00C0-\u1EF9 ]+/g, '').trim()
      if (safeName) {
        setOutputFileName(`Chat_${safeName.slice(0, 35).replace(/\s+/g, '_')}`)
      }
      setStatusMessage(`Đã nạp cuộc trò chuyện "${session.title}" (${session.source})`)
      setStatusTone('success')
    } else {
      setStatusMessage(res.error || 'Không thể tải nội dung cuộc trò chuyện.')
      setStatusTone('error')
    }
  }

  const handlePasteClipboard = async () => {
    const text = await window.aiOffice.pdf2wReadClipboard()
    if (text && text.trim()) {
      setMarkdownInput(text)
      setStatusMessage(`Đã dán ${text.length.toLocaleString()} ký tự từ Clipboard!`)
      setStatusTone('success')
    } else {
      setStatusMessage('Clipboard hiện đang trống!')
      setStatusTone('error')
    }
  }

  const handlePickTextFile = async () => {
    const filePath = await window.aiOffice.pdf2wPickFile('text')
    if (!filePath) return
    const res = await window.aiOffice.pdf2wReadFile(filePath)
    if (res.ok && res.content !== undefined) {
      setMarkdownInput(res.content)
      const base =
        filePath
          .split(/[\\/]/)
          .pop()
          ?.replace(/\.[^.]+$/, '') || 'Tai_lieu_Word'
      setOutputFileName(`${base}_Word`)
      setStatusMessage(`Đã tải tệp văn bản: ${filePath.split(/[\\/]/).pop()}`)
      setStatusTone('success')
    } else {
      setStatusMessage(res.error || 'Không thể đọc tệp văn bản.')
      setStatusTone('error')
    }
  }

  const selectPdfFile = (filePath: string) => {
    setSelectedPdfPath(filePath)
    setPagesByIndex({})
    setFailedPages([])
    setLastCreatedPath(null)
    const fileName = filePath.split(/[\\/]/).pop() || 'De_Thi.pdf'
    const base = fileName.replace(/\.pdf$/i, '')
    setOutputFileName(`${base}_Word`)
    const sepIdx = Math.max(filePath.lastIndexOf('/'), filePath.lastIndexOf('\\'))
    if (sepIdx > 0) {
      setSaveDir(
        sepIdx === 2 && filePath[1] === ':' ? filePath.slice(0, 3) : filePath.slice(0, sepIdx),
      )
    }
    setStatusMessage(`Đã chọn tệp PDF: ${fileName} — Bấm nút Chuyển Đổi để bắt đầu!`)
    setStatusTone('info')
  }

  const orderedPagesFromMap = useCallback(
    (map: Record<number, Pdf2wPageExtraction>): Pdf2wPageExtraction[] =>
      Object.keys(map)
        .map(Number)
        .sort((a, b) => a - b)
        .map((k) => map[k]),
    [],
  )

  const saveExamPagesDocx = useCallback(
    async (
      orderedPages: Pdf2wPageExtraction[],
      modelLabel: string,
      signal?: AbortSignal,
      warnings?: string[],
    ) => {
      const config = buildFormatConfig()
      setProgressPercent(90)
      setStatusMessage('Đang dựng cấu trúc đề thi chuẩn, công thức OMML và bảng biểu Word...')
      const docxBytes = await buildExamDocxBytes(orderedPages, config, signal)
      if (signal?.aborted) {
        throw new DOMException('Chuyển đổi bị hủy', 'AbortError')
      }
      const defaultBase =
        outputFileName ||
        (selectedPdfPath
          ? selectedPdfPath
              .split(/[\\/]/)
              .pop()
              ?.replace(/\.pdf$/i, '')
          : '') ||
        'Tai_lieu_PDF_Chuyen_Doi'

      const saved = await window.aiOffice.pdf2wSaveDocx({
        bytes: docxBytes,
        defaultBaseName: defaultBase,
        preferredDir: saveDir || undefined,
      })

      if (saved.ok && saved.path) {
        setLastCreatedPath(saved.path)
        setProgressPercent(100)
        const warnCount = warnings?.length || 0
        const extraInfo = warnCount > 0 ? ` (${warnCount} lưu ý bố cục/OCR)` : ''
        setStatusMessage(
          `Chuyển đổi PDF thành công (${modelLabel || 'Cục bộ'}): ${saved.path.split(/[\\/]/).pop()}${extraInfo}`,
        )
        setStatusTone('success')
      } else {
        setProgressPercent(0)
        setStatusMessage(saved.error || 'Không thể lưu tệp Word.')
        setStatusTone('error')
      }
    },
    [buildFormatConfig, outputFileName, saveDir, selectedPdfPath],
  )

  const handleRetryFailedPage = async (fp: Pdf2wFailedPage) => {
    if (isConverting || !selectedPdfPath) return
    const abortController = new AbortController()
    abortControllerRef.current = abortController
    setRetryingPageIndex(fp.pageIndex)
    setIsConverting(true)
    setProgressPercent(25)
    setStatusMessage(`Đang thử lại trang ${fp.pageNumber} với ${geminiModel || 'Gemini'}...`)
    setStatusTone('info')
    try {
      const res = await window.aiOffice.pdf2wRetryPage({
        pdfPath: selectedPdfPath,
        pageIndex: fp.pageIndex,
        model: geminiModel || undefined,
      })
      if (abortController.signal.aborted || res.cancelled) {
        setStatusMessage('Tác vụ chuyển đổi đã được hủy.')
        setStatusTone('info')
        return
      }
      if (!res.ok || !res.pageData) {
        const errText = res.error || `Thử lại trang ${fp.pageNumber} thất bại.`
        setFailedPages((prev) =>
          prev.map((item) =>
            item.pageIndex === fp.pageIndex ? { ...item, error: errText } : item,
          ),
        )
        setStatusMessage(errText)
        setStatusTone('error')
        return
      }
      const nextMap: Record<number, Pdf2wPageExtraction> = {
        ...pagesByIndex,
        [fp.pageIndex]: res.pageData,
      }
      const nextFailed = failedPages.filter((item) => item.pageIndex !== fp.pageIndex)
      setPagesByIndex(nextMap)
      setFailedPages(nextFailed)
      if (nextFailed.length === 0) {
        await saveExamPagesDocx(
          orderedPagesFromMap(nextMap),
          res.modelUsed || geminiModel || 'Gemini',
          abortController.signal,
        )
      } else {
        setStatusMessage(
          `Đã khôi phục trang ${fp.pageNumber}. Còn ${nextFailed.length} trang chưa hoàn tất.`,
        )
        setStatusTone('error')
      }
    } catch (err) {
      setProgressPercent(0)
      if (abortController.signal.aborted || (err instanceof Error && err.name === 'AbortError')) {
        setStatusMessage('Tác vụ chuyển đổi đã được hủy.')
        setStatusTone('info')
      } else {
        setStatusMessage(err instanceof Error ? err.message : String(err))
        setStatusTone('error')
      }
    } finally {
      abortControllerRef.current = null
      setRetryingPageIndex(null)
      setIsConverting(false)
    }
  }

  const handlePickPdfFile = async () => {
    const filePath = await window.aiOffice.pdf2wPickFile('pdf')
    if (filePath) selectPdfFile(filePath)
  }

  const handleLoadRecentPdf = () => {
    const item = recentPdfs[selectedRecentPdfIdx]
    if (item) selectPdfFile(item.path)
  }

  const handleCancelConvert = async () => {
    if (!isConverting) return
    abortControllerRef.current?.abort()
    try {
      await window.aiOffice.pdf2wCancelAnalyze()
      setStatusMessage('Đang hủy tác vụ chuyển đổi...')
      setStatusTone('info')
    } catch {
      // ignore
    }
  }

  const handleConvert = async () => {
    if (isConverting) return
    const config = buildFormatConfig()
    const abortController = new AbortController()
    abortControllerRef.current = abortController

    if (activeTab === 'chat') {
      if (!markdownInput.trim()) {
        setStatusMessage(
          'Vui lòng nhập hoặc nạp nội dung văn bản / trò chuyện trước khi xuất Word!',
        )
        setStatusTone('error')
        abortControllerRef.current = null
        return
      }
      setIsConverting(true)
      setProgressPercent(35)
      setStatusMessage('Đang phân tích cú pháp LaTeX -> OMML và đóng gói tệp Word (.docx)...')
      setStatusTone('info')
      try {
        const docxBytes = await parseAndConvertToDocxBytes(
          markdownInput,
          config,
          abortController.signal,
        )
        setProgressPercent(85)
        const saved = await window.aiOffice.pdf2wSaveDocx({
          bytes: docxBytes,
          defaultBaseName: outputFileName || 'Tai_lieu_Word',
          preferredDir: saveDir || undefined,
        })
        if (saved.ok && saved.path) {
          setLastCreatedPath(saved.path)
          setProgressPercent(100)
          setStatusMessage(`Xuất thành công: ${saved.path.split(/[\\/]/).pop()} (${saved.path})`)
          setStatusTone('success')
        } else {
          setProgressPercent(0)
          setStatusMessage(saved.error || 'Lỗi khi lưu tệp Word.')
          setStatusTone('error')
        }
      } catch (err) {
        setProgressPercent(0)
        if (abortController.signal.aborted || (err instanceof Error && err.name === 'AbortError')) {
          setStatusMessage('Tác vụ xuất Word đã được hủy.')
          setStatusTone('info')
        } else {
          setStatusMessage(err instanceof Error ? err.message : String(err))
          setStatusTone('error')
        }
      } finally {
        abortControllerRef.current = null
        setIsConverting(false)
      }
      return
    }

    // PDF Exam Mode
    if (!selectedPdfPath) {
      setStatusMessage('Vui lòng chọn một tệp PDF đề thi trước khi chuyển đổi!')
      setStatusTone('error')
      abortControllerRef.current = null
      return
    }

    setIsConverting(true)
    setFailedPages([])
    setPagesByIndex({})
    setLastCreatedPath(null)
    setProgressPercent(10)
    setStatusMessage(
      pdfEngineMode === 'local'
        ? 'Đang phân tích bố cục PDF và nhận diện OCR tiếng Việt cục bộ...'
        : `Đang kết xuất trang PDF và gửi tới Google Gemini AI (${geminiModel || 'mặc định'})...`,
    )
    setStatusTone('info')

    try {
      const analysis = await window.aiOffice.pdf2wAnalyzePdf({
        pdfPath: selectedPdfPath,
        mode: pdfEngineMode,
        model: pdfEngineMode === 'cloud' && geminiModel ? geminiModel : undefined,
      })
      if (abortController.signal.aborted || analysis.cancelled) {
        throw new DOMException('Chuyển đổi bị hủy', 'AbortError')
      }
      const returnedFailed = analysis.failedPages ?? []
      const returnedMap = analysis.pagesByIndex ?? {}
      if (returnedFailed.length > 0) {
        setPagesByIndex(returnedMap)
        setFailedPages(returnedFailed)
        setProgressPercent(0)
        const okCount = Object.keys(returnedMap).length
        setStatusMessage(
          okCount > 0
            ? `Đã giữ ${okCount} trang thành công; ${returnedFailed.length} trang gặp lỗi — bấm "Thử lại" bên dưới để hoàn tất.`
            : analysis.error || returnedFailed[0].error || 'Chuyển đổi PDF thất bại.',
        )
        setStatusTone('error')
        return
      }
      if (!analysis.ok) {
        setProgressPercent(0)
        setStatusMessage(analysis.error || 'Chuyển đổi PDF thất bại.')
        setStatusTone('error')
        return
      }

      if (analysis.docxBytes) {
        const defaultBase =
          outputFileName ||
          (selectedPdfPath
            ? selectedPdfPath
                .split(/[\\/]/)
                .pop()
                ?.replace(/\.pdf$/i, '')
            : '') ||
          'Tai_lieu_PDF_Chuyen_Doi'

        const saved = await window.aiOffice.pdf2wSaveDocx({
          bytes: analysis.docxBytes,
          defaultBaseName: defaultBase,
          preferredDir: saveDir || undefined,
        })
        if (saved.ok && saved.path) {
          setLastCreatedPath(saved.path)
          setProgressPercent(100)
          const warnCount = analysis.warnings?.length || 0
          const extraInfo = warnCount > 0 ? ` (${warnCount} lưu ý bố cục/OCR)` : ''
          setStatusMessage(
            `Chuyển đổi PDF thành công (${analysis.modelUsed || 'Cục bộ'}): ${saved.path.split(/[\\/]/).pop()}${extraInfo}`,
          )
          setStatusTone('success')
        } else {
          setProgressPercent(0)
          setStatusMessage(saved.error || 'Không thể lưu tệp Word.')
          setStatusTone('error')
        }
      } else if (analysis.pages) {
        await saveExamPagesDocx(
          analysis.pages,
          analysis.modelUsed || geminiModel || 'Gemini',
          abortController.signal,
          analysis.warnings,
        )
      } else {
        throw new Error('Không nhận được dữ liệu kết quả chuyển đổi.')
      }
    } catch (err) {
      setProgressPercent(0)
      if (abortController.signal.aborted || (err instanceof Error && err.name === 'AbortError')) {
        setStatusMessage('Tác vụ chuyển đổi đã được hủy.')
        setStatusTone('info')
      } else {
        setStatusMessage(err instanceof Error ? err.message : String(err))
        setStatusTone('error')
      }
    } finally {
      abortControllerRef.current = null
      setIsConverting(false)
    }
  }

  return (
    <div className="pdf2w-root">
      {/* Header with Shared Gemini AI Status */}
      <div className="pdf2w-header">
        <div className="pdf2w-header-left">
          <div className="pdf2w-logo-badge">P2W</div>
          <div className="pdf2w-title-group">
            <h1>Chuyển Đổi Pdf2w Sang Word</h1>
            <p>
              Chuẩn đề thi THPT &amp; ĐH • Công thức toán học OMML • Bảng biểu số liệu &amp; hình vẽ
            </p>
          </div>
        </div>

        <div className="pdf2w-ai-status-bar">
          <div className={`pdf2w-ai-pill ${geminiConfigured ? 'is-ready' : 'is-missing'}`}>
            <span className="pdf2w-ai-dot" />
            <span>Google Gemini AI</span>
          </div>
          <select
            className="pdf2w-select"
            data-testid="pdf2w-model-select"
            aria-label="Chọn mô hình Google Gemini"
            disabled={isConverting}
            value={geminiModel}
            onChange={(e) => {
              modelManuallyPickedRef.current = true
              setGeminiModel(e.target.value)
            }}
          >
            {(availableModels.length > 0 ? availableModels : geminiModel ? [geminiModel] : []).map(
              (m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ),
            )}
          </select>
          <button
            type="button"
            className="pdf2w-btn"
            onClick={onOpenAiSettings}
            title="Mở Cài đặt Mô hình AI của DTOffice"
          >
            ⚙️ Cấu hình AI
          </button>
        </div>
      </div>

      {/* Mode Switch Tabs */}
      <div className="pdf2w-tabs">
        <button
          type="button"
          className={`pdf2w-tab-btn ${activeTab === 'pdf' ? 'is-active' : ''}`}
          onClick={() => setActiveTab('pdf')}
        >
          📄 Chuyển đổi tệp PDF sang Word
        </button>
        <button
          type="button"
          className={`pdf2w-tab-btn ${activeTab === 'chat' ? 'is-active' : ''}`}
          onClick={() => setActiveTab('chat')}
        >
          💬 Chuyển văn bản / AI Chat sang Word
        </button>
      </div>

      {/* Main Content Area */}
      <div className="pdf2w-grid">
        {/* Left Column: Active Tab Input */}
        <div className="pdf2w-card">
          {activeTab === 'pdf' ? (
            <>
              <h3 className="pdf2w-card-title">
                <span>1. Chọn Tệp PDF Cần Chuyển Đổi</span>
              </h3>

              {!selectedPdfPath ? (
                <>
                  <div
                    className={`pdf2w-dropzone ${isDraggingPdf ? 'is-dragging' : ''}`}
                    data-local-dropzone="pdf2w"
                    onClick={() => void handlePickPdfFile()}
                    onDragEnter={(e) => {
                      e.preventDefault()
                      setIsDraggingPdf(true)
                    }}
                    onDragOver={(e) => {
                      e.preventDefault()
                      setIsDraggingPdf(true)
                    }}
                    onDragLeave={(e) => {
                      e.preventDefault()
                      if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
                        setIsDraggingPdf(false)
                      }
                    }}
                    onDragEnd={() => {
                      setIsDraggingPdf(false)
                    }}
                    onDrop={async (e) => {
                      e.preventDefault()
                      setIsDraggingPdf(false)
                      if (pdfDropBusyRef.current) return
                      const files = Array.from(e.dataTransfer?.files ?? [])
                      const pdfFile = files.find((f) => f.name.toLowerCase().endsWith('.pdf'))
                      if (!pdfFile) {
                        setStatusMessage('Vui lòng thả tệp định dạng .pdf.')
                        setStatusTone('error')
                        return
                      }
                      pdfDropBusyRef.current = true
                      try {
                        const authorized = await window.aiOffice.pdf2wAuthorizeDroppedPdf(pdfFile)
                        if (authorized) {
                          selectPdfFile(authorized)
                        } else {
                          setStatusMessage('Tệp PDF kéo-thả không hợp lệ hoặc không thể truy cập.')
                          setStatusTone('error')
                        }
                      } catch (err) {
                        setStatusMessage(
                          err instanceof Error
                            ? `Không thể nạp tệp PDF: ${err.message}`
                            : 'Tệp PDF kéo-thả không hợp lệ hoặc không thể truy cập.',
                        )
                        setStatusTone('error')
                      } finally {
                        setIsDraggingPdf(false)
                        pdfDropBusyRef.current = false
                      }
                    }}
                  >
                    <div className="pdf2w-dropzone-icon">📄</div>
                    <div className="pdf2w-dropzone-title">
                      Kéo thả tệp PDF vào đây hoặc bấm để chọn tệp (.pdf)
                    </div>
                    <button
                      type="button"
                      className="pdf2w-btn pdf2w-btn-choose"
                      onClick={(e) => {
                        e.stopPropagation()
                        void handlePickPdfFile()
                      }}
                    >
                      📁 Chọn tệp PDF từ máy tính
                    </button>
                    <div className="pdf2w-dropzone-sub">
                      Hỗ trợ PDF đề thi, bài tập và tài liệu khoa học có công thức &amp; hình vẽ
                    </div>
                  </div>

                  {recentPdfs.length > 0 && (
                    <div className="pdf2w-recent-bar">
                      <span className="pdf2w-recent-label">Tệp gần đây:</span>
                      <select
                        className="pdf2w-select"
                        style={{ flex: 1 }}
                        value={selectedRecentPdfIdx}
                        onChange={(e) => setSelectedRecentPdfIdx(Number(e.target.value))}
                      >
                        {recentPdfs.map((p, idx) => (
                          <option key={p.path} value={idx}>
                            {p.name} ({Math.max(1, Math.round(p.sizeBytes / 1024))} KB)
                          </option>
                        ))}
                      </select>
                      <button type="button" className="pdf2w-btn" onClick={handleLoadRecentPdf}>
                        Nạp
                      </button>
                      <button
                        type="button"
                        className="pdf2w-btn"
                        onClick={() => void refreshRecentPdfs()}
                        title="Làm mới danh sách"
                      >
                        🔄
                      </button>
                    </div>
                  )}
                </>
              ) : (
                <>
                  <div className="pdf2w-selected-card">
                    <div className="pdf2w-selected-card-main">
                      <span className="pdf2w-selected-file-icon">📄</span>
                      <div className="pdf2w-selected-file-info">
                        <div className="pdf2w-selected-file-name" title={selectedPdfPath}>
                          {selectedPdfPath.split(/[\\/]/).pop()}
                        </div>
                        <div className="pdf2w-selected-file-meta">
                          <span className="pdf2w-dot-indicator" />
                          Tệp PDF đã sẵn sàng chuyển đổi sang Word
                        </div>
                      </div>
                    </div>
                    <div className="pdf2w-selected-card-actions">
                      <button
                        type="button"
                        className="pdf2w-btn"
                        onClick={() => void handlePickPdfFile()}
                        title="Chọn tệp PDF khác"
                      >
                        🔄 Đổi tệp khác
                      </button>
                      <button
                        type="button"
                        className="pdf2w-btn pdf2w-btn-remove"
                        onClick={() => setSelectedPdfPath(null)}
                        title="Bỏ tệp đã chọn"
                      >
                        ✕
                      </button>
                    </div>
                  </div>

                  <div
                    style={{
                      marginTop: '12px',
                      padding: '12px',
                      background: '#f8fafc',
                      borderRadius: '8px',
                      border: '1px solid #e2e8f0',
                    }}
                  >
                    <div
                      style={{
                        fontWeight: 600,
                        fontSize: '13px',
                        marginBottom: '8px',
                        color: '#1e293b',
                      }}
                    >
                      Công nghệ nhận diện &amp; chuyển đổi:
                    </div>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                      <label
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          cursor: 'pointer',
                          fontSize: '13px',
                          fontWeight: pdfEngineMode === 'local' ? 600 : 400,
                        }}
                      >
                        <input
                          type="radio"
                          name="pdfEngineMode"
                          checked={pdfEngineMode === 'local'}
                          onChange={() => setPdfEngineMode('local')}
                        />
                        <span>
                          ⚡ Cục bộ &amp; OCR tiếng Việt (Apple Vision / Windows - Ngoại tuyến 100%,
                          bảo mật)
                        </span>
                      </label>
                      <label
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          cursor: 'pointer',
                          fontSize: '13px',
                          fontWeight: pdfEngineMode === 'cloud' ? 600 : 400,
                        }}
                      >
                        <input
                          type="radio"
                          name="pdfEngineMode"
                          checked={pdfEngineMode === 'cloud'}
                          onChange={() => setPdfEngineMode('cloud')}
                        />
                        <span>
                          ☁️ Google Gemini AI (Chuyên biệt đề thi chuẩn hóa THPT phân loại câu hỏi)
                        </span>
                      </label>
                    </div>
                  </div>

                  <div className="pdf2w-tips-strip">
                    {pdfEngineMode === 'local'
                      ? '✨ Tự động nhận diện trang scan không có lớp chữ và chạy OCR tiếng Việt từng trang; tài liệu lai (hybrid) giữ nguyên text kỹ thuật số; bảo toàn hình ảnh, bảng biểu và bố cục.'
                      : '✨ Tự động nhận diện công thức toán học OMML, trắc nghiệm 4 đáp án (A, B, C, D), bảng Đúng/Sai và tách hình vẽ minh họa.'}
                  </div>
                </>
              )}
            </>
          ) : (
            <>
              <h3 className="pdf2w-card-title">
                <span>1. Nguồn Nội Dung Trò Chuyện AI / Văn Bản LaTeX</span>
                <div className="pdf2w-row">
                  <button
                    type="button"
                    className="pdf2w-btn"
                    onClick={() => void handlePasteClipboard()}
                  >
                    📋 Dán Clipboard
                  </button>
                  <button
                    type="button"
                    className="pdf2w-btn"
                    onClick={() => {
                      setMarkdownInput(SAMPLE_PHYSICS_CHAT)
                      setOutputFileName('Chuyen_De_Vat_Ly_12_Word')
                    }}
                  >
                    🧪 Mẫu Vật Lý 12
                  </button>
                  <button
                    type="button"
                    className="pdf2w-btn"
                    onClick={() => void handlePickTextFile()}
                  >
                    📂 Mở File
                  </button>
                  <button
                    type="button"
                    className="pdf2w-btn pdf2w-btn-danger"
                    onClick={() => setMarkdownInput('')}
                  >
                    🗑️ Xóa
                  </button>
                </div>
              </h3>

              {chatSessions.length > 0 && (
                <div className="pdf2w-recent-bar">
                  <span className="pdf2w-recent-label">Cuộc trò chuyện:</span>
                  <select
                    className="pdf2w-select"
                    style={{ flex: 1 }}
                    value={selectedSessionIdx}
                    onChange={(e) => setSelectedSessionIdx(Number(e.target.value))}
                  >
                    {chatSessions.map((s, idx) => (
                      <option key={`${s.source}-${s.id}`} value={idx}>
                        [{s.source}] {s.title} ({s.updatedAt})
                      </option>
                    ))}
                  </select>
                  <button
                    type="button"
                    className="pdf2w-btn"
                    onClick={() => void handleLoadSelectedSession()}
                  >
                    📥 Nạp
                  </button>
                </div>
              )}

              <textarea
                className="pdf2w-textarea"
                value={markdownInput}
                onChange={(e) => setMarkdownInput(e.target.value)}
                placeholder="Dán nội dung trò chuyện AI, bài giải Toán/Lý/Hóa hoặc văn bản chứa công thức $...$, $$...$$ vào đây..."
              />
            </>
          )}
        </div>

        {/* Right Column: Formatting & Output Options */}
        <div className="pdf2w-card">
          <h3 className="pdf2w-card-title">
            <span>2. Tùy Chỉnh Định Dạng Trang Word (.docx)</span>
          </h3>

          <div className="pdf2w-form-grid">
            <div className="pdf2w-form-row">
              <label className="pdf2w-form-label">Phông chữ:</label>
              <select
                className="pdf2w-select"
                value={fontName}
                onChange={(e) => setFontName(e.target.value)}
              >
                <option value="Times New Roman">Times New Roman</option>
                <option value="Arial">Arial</option>
                <option value="Inter">Inter</option>
                <option value="Calibri">Calibri</option>
                <option value="Cambria">Cambria</option>
              </select>
            </div>

            <div className="pdf2w-form-row">
              <label className="pdf2w-form-label">Cỡ chữ (pt):</label>
              <select
                className="pdf2w-select"
                value={fontSizePt}
                onChange={(e) => setFontSizePt(Number(e.target.value))}
              >
                <option value={11}>11 pt</option>
                <option value={12}>12 pt (Chuẩn Đề Thi)</option>
                <option value={13}>13 pt (Chuẩn Văn Bản)</option>
                <option value={14}>14 pt</option>
              </select>
            </div>

            <div className="pdf2w-form-row">
              <label className="pdf2w-form-label">Canh lề:</label>
              <select
                className="pdf2w-select"
                value={textAlign}
                onChange={(e) =>
                  setTextAlign(e.target.value as 'left' | 'right' | 'center' | 'justify')
                }
              >
                <option value="justify">Canh đều hai bên (Justify)</option>
                <option value="left">Canh trái (Left)</option>
                <option value="center">Canh giữa (Center)</option>
                <option value="right">Canh phải (Right)</option>
              </select>
            </div>

            <div className="pdf2w-form-row">
              <label className="pdf2w-form-label">Giãn dòng:</label>
              <select
                className="pdf2w-select"
                value={lineSpacing}
                onChange={(e) => setLineSpacing(Number(e.target.value))}
              >
                <option value={1.15}>1.15 (Chuẩn Đề Thi)</option>
                <option value={1.3}>1.3</option>
                <option value={1.5}>1.5</option>
              </select>
            </div>

            <div className="pdf2w-form-row">
              <label className="pdf2w-form-label">Căn lề A4:</label>
              <select
                className="pdf2w-select"
                value={marginPreset}
                onChange={(e) => setMarginPreset(e.target.value)}
              >
                <option value="Chuẩn Đề Thi (1.5cm - 1.8cm)">Chuẩn Đề Thi (1.5cm - 1.8cm)</option>
                <option value="Chuẩn (2.0cm - 2.5cm)">Chuẩn (2.0cm - 2.5cm)</option>
                <option value="Rộng (2.54cm - 3.0cm)">Rộng (2.54cm - 3.0cm)</option>
              </select>
            </div>

            <div className="pdf2w-form-row">
              <label className="pdf2w-form-label">Tên tệp xuất:</label>
              <input
                type="text"
                className="pdf2w-input"
                value={outputFileName}
                onChange={(e) => setOutputFileName(e.target.value)}
                placeholder="Tên tệp Word..."
              />
            </div>
          </div>

          <div className="pdf2w-checkbox-list">
            <label className="pdf2w-checkbox-row">
              <input
                type="checkbox"
                checked={highlightHeadings}
                onChange={(e) => setHighlightHeadings(e.target.checked)}
              />
              <span>Tô màu nhấn tiêu đề &amp; nhãn câu hỏi (Câu 1, Câu 2...)</span>
            </label>
            <label className="pdf2w-checkbox-row">
              <input
                type="checkbox"
                checked={calloutBoxes}
                onChange={(e) => setCalloutBoxes(e.target.checked)}
              />
              <span>Đóng khung màu cho phần Ghi chú / Lời giải</span>
            </label>
            <label className="pdf2w-checkbox-row">
              <input
                type="checkbox"
                checked={zebraTables}
                onChange={(e) => setZebraTables(e.target.checked)}
              />
              <span>Định dạng bảng số liệu &amp; bảng Đúng/Sai chuyên nghiệp</span>
            </label>
            <label className="pdf2w-checkbox-row">
              <input
                type="checkbox"
                checked={pageNumbers}
                onChange={(e) => setPageNumbers(e.target.checked)}
              />
              <span>Tự động đánh số trang ở chân trang (Trang X / Y)</span>
            </label>
            {activeTab === 'chat' && (
              <label className="pdf2w-checkbox-row">
                <input
                  type="checkbox"
                  checked={chatCardStyle}
                  onChange={(e) => setChatCardStyle(e.target.checked)}
                />
                <span>Đóng khung phân biệt lượt hỏi Người dùng &amp; Trợ lý AI</span>
              </label>
            )}
          </div>

          <div className="pdf2w-row" style={{ marginTop: '10px', width: '100%', gap: '8px' }}>
            <button
              type="button"
              className="pdf2w-btn pdf2w-btn-primary"
              style={{ flex: 1 }}
              disabled={isConverting}
              onClick={() => void handleConvert()}
            >
              {isConverting
                ? '⏳ ĐANG XỬ LÝ CHUYỂN ĐỔI...'
                : activeTab === 'pdf'
                  ? '✨ BẮT ĐẦU CHUYỂN ĐỔI SANG WORD (.DOCX)'
                  : '✨ XUẤT NỘI DUNG SANG WORD (.DOCX)'}
            </button>
            {isConverting && activeTab === 'pdf' && (
              <button
                type="button"
                className="pdf2w-btn pdf2w-btn-danger"
                onClick={() => void handleCancelConvert()}
                title="Hủy tác vụ phân tích PDF đang chạy"
              >
                ⏹ Hủy
              </button>
            )}
          </div>
        </div>
      </div>

      {/* Progress & Quick Actions Footer */}
      <div className="pdf2w-footer-card">
        {isConverting && (
          <div className="pdf2w-progress-track">
            <div className="pdf2w-progress-fill" style={{ width: `${progressPercent}%` }} />
          </div>
        )}
        {failedPages.length > 0 && (
          <div
            data-testid="pdf2w-failed-pages"
            style={{
              display: 'flex',
              flexDirection: 'column',
              gap: '6px',
              padding: '8px 10px',
              marginBottom: '8px',
              background: '#fef2f2',
              border: '1px solid #fecaca',
              borderRadius: '8px',
              fontSize: '12px',
            }}
          >
            {failedPages.map((fp) => (
              <div
                key={fp.pageIndex}
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  gap: '8px',
                }}
              >
                <span style={{ color: '#991b1b' }}>
                  Trang {fp.pageNumber}: {fp.error}
                </span>
                <button
                  type="button"
                  className="pdf2w-btn pdf2w-btn-retry-page"
                  data-testid={`pdf2w-retry-page-${fp.pageNumber}`}
                  disabled={isConverting}
                  onClick={() => void handleRetryFailedPage(fp)}
                >
                  {retryingPageIndex === fp.pageIndex
                    ? `Đang thử lại trang ${fp.pageNumber}...`
                    : `🔄 Thử lại trang ${fp.pageNumber}`}
                </button>
              </div>
            ))}
            {Object.keys(pagesByIndex).length > 0 && (
              <div style={{ display: 'flex', justifyContent: 'flex-end', marginTop: '2px' }}>
                <button
                  type="button"
                  className="pdf2w-btn"
                  disabled={isConverting}
                  onClick={() => {
                    const ordered = orderedPagesFromMap(pagesByIndex)
                    void saveExamPagesDocx(ordered, geminiModel || 'Gemini')
                  }}
                >
                  💾 Xuất {Object.keys(pagesByIndex).length} trang đã xong (.docx)
                </button>
              </div>
            )}
          </div>
        )}
        <div className="pdf2w-status-line">
          <div className={`pdf2w-status-text is-${statusTone}`}>
            {statusTone === 'error' && '⚠️ '}
            {statusTone === 'success' && '✅ '}
            {statusTone === 'info' && 'ℹ️ '}
            <span>{statusMessage}</span>
          </div>
          <div className="pdf2w-row">
            <button
              type="button"
              className="pdf2w-btn pdf2w-btn-success"
              disabled={!lastCreatedPath}
              onClick={() => {
                if (lastCreatedPath) onOpenDocxPath(lastCreatedPath)
              }}
            >
              📄 Mở trực tiếp trong DTOffice
            </button>
            <button
              type="button"
              className="pdf2w-btn"
              disabled={!lastCreatedPath}
              onClick={() => {
                if (lastCreatedPath) onRevealPath(lastCreatedPath)
              }}
            >
              📁 Hiển thị trong Finder
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}
