import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import { latexToOmml, ommlToMathML, type FormulaDisplay } from '@dtoffice/docx-engine'
import { MathfieldElement } from 'mathlive'
import 'mathlive/fonts.css'
import 'mathlive/static.css'
import { t, useI18n, type StringKey } from '../i18n/locale'
import {
  equationBlockJson,
  inlineEquationNodeJson,
  normalizeMathLiveLatex,
  resolveEquationSizeHalfPoints,
} from '../editor/equation'
import { useModalKeys } from './modal-keys'

// Configure MathLive for 100% offline execution (fonts are bundled via mathlive/fonts.css)
try {
  MathfieldElement.fontsDirectory = null
  MathfieldElement.soundsDirectory = null
} catch {
  // Ignore in non-browser unit test environments
}

/** Built-in equation library (the common preset set for the "Insert Equation" dropdown) */
export const BUILTIN_EQUATIONS: Array<{ name: string; nameKey: StringKey; latex: string }> = [
  { name: 'Area of Circle', nameKey: 'appEqCircleArea', latex: 'A = \\pi r^2' },
  {
    name: 'Binomial Theorem',
    nameKey: 'appEqBinomial',
    latex: '(x+a)^n = \\sum_{k=0}^{n} \\binom{n}{k} x^k a^{n-k}',
  },
  {
    name: 'Expansion of a Sum',
    nameKey: 'appEqSumExpansion',
    latex: '(1+x)^n = 1 + \\frac{nx}{1!} + \\frac{n(n-1)x^2}{2!} + \\cdots',
  },
  {
    name: 'Fourier Series',
    nameKey: 'appEqFourier',
    latex:
      'f(x) = a_0 + \\sum_{n=1}^{\\infty} \\left( a_n \\cos \\frac{n\\pi x}{L} + b_n \\sin \\frac{n\\pi x}{L} \\right)',
  },
  { name: 'Pythagorean Theorem', nameKey: 'appEqPythagorean', latex: 'a^2 + b^2 = c^2' },
  {
    name: 'Quadratic Formula',
    nameKey: 'appEqQuadratic',
    latex: 'x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}',
  },
  {
    name: 'Taylor Expansion',
    nameKey: 'appEqTaylor',
    latex:
      'e^x = 1 + \\frac{x}{1!} + \\frac{x^2}{2!} + \\frac{x^3}{3!} + \\cdots, -\\infty < x < \\infty',
  },
  {
    name: 'Trig Identity',
    nameKey: 'appEqTrigIdentity',
    latex:
      '\\sin \\alpha \\pm \\sin \\beta = 2 \\sin \\frac{1}{2} (\\alpha \\pm \\beta) \\cos \\frac{1}{2} (\\alpha \\mp \\beta)',
  },
]

interface MathToolbarItem {
  label: string
  title: string
  latex: string
}

type ToolbarCategoryId = 'structures' | 'calculus' | 'matrices' | 'greek' | 'symbols'

interface ToolbarCategory {
  id: ToolbarCategoryId
  title: string
  badge: string
  items: MathToolbarItem[]
}

/** MathType-standard toolbar categories for 100% offline visual equation authoring */
export const MATHTYPE_TOOLBAR_CATEGORIES: ToolbarCategory[] = [
  {
    id: 'structures',
    title: 'Phân số, Căn & Mũ',
    badge: 'ᵃ⁄🄱 √x xⁿ',
    items: [
      { label: 'ᵃ⁄🄱', title: 'Phân số (Fraction)', latex: '\\frac{#0}{#?}' },
      { label: 'ᵈᵃ⁄🄱', title: 'Phân số lớn (Display Fraction)', latex: '\\dfrac{#0}{#?}' },
      { label: '√x', title: 'Căn bậc hai (Square Root)', latex: '\\sqrt{#0}' },
      { label: 'ⁿ√x', title: 'Căn bậc n (Nth Root)', latex: '\\sqrt[#?]{#0}' },
      { label: '³√x', title: 'Căn bậc ba (Cube Root)', latex: '\\sqrt[3]{#0}' },
      { label: 'xⁿ', title: 'Chỉ số trên / Số mũ (Superscript)', latex: '#0^{#?}' },
      { label: 'xᵢ', title: 'Chỉ số dưới (Subscript)', latex: '#0_{#?}' },
      { label: 'xᵢⁿ', title: 'Chỉ số dưới & trên (Sub-Superscript)', latex: '#0_{#?}^{#?}' },
      { label: '(ⁿₖ)', title: 'Tổ hợp (Binomial)', latex: '\\binom{#0}{#?}' },
      { label: 'eˣ', title: 'Hàm mũ cơ số e', latex: 'e^{#0}' },
      { label: '10ˣ', title: 'Lũy thừa cơ số 10', latex: '10^{#0}' },
      { label: '|x|', title: 'Giá trị tuyệt đối', latex: '\\left|#0\\right|' },
    ],
  },
  {
    id: 'calculus',
    title: 'Tích phân, Tổng & Lim',
    badge: '∫ ∑ lim',
    items: [
      { label: '∫', title: 'Tích phân bất định (Integral)', latex: '\\int {#0}\\,\\mathrm{d}x' },
      {
        label: '∫ₐᵇ',
        title: 'Tích phân xác định (Definite Integral)',
        latex: '\\int_{#?}^{#?} {#0}\\,\\mathrm{d}x',
      },
      { label: '∬', title: 'Tích phân kép (Double Integral)', latex: '\\iint_{#?} {#0}' },
      { label: '∭', title: 'Tích phân bội ba (Triple Integral)', latex: '\\iiint_{#?} {#0}' },
      { label: '∮', title: 'Tích phân đường kín (Contour Integral)', latex: '\\oint_{#?} {#0}' },
      { label: '∑ᵢⁿ', title: 'Tổng Sigma có cận (Summation)', latex: '\\sum_{#?}^{#?} {#0}' },
      { label: '∑ᵢ', title: 'Tổng Sigma cận dưới', latex: '\\sum_{#?} {#0}' },
      { label: '∏ᵢⁿ', title: 'Tích Pi có cận (Product)', latex: '\\prod_{#?}^{#?} {#0}' },
      { label: 'lim', title: 'Giới hạn (Limit)', latex: '\\lim_{#? \\to #?} {#0}' },
      { label: 'lim→∞', title: 'Giới hạn khi x → ∞', latex: '\\lim_{x \\to \\infty} {#0}' },
      { label: 'lim→0', title: 'Giới hạn khi x → 0', latex: '\\lim_{x \\to 0} {#0}' },
      {
        label: 'ᵈʸ⁄ᵈˣ',
        title: 'Đạo hàm (Derivative)',
        latex: '\\frac{\\mathrm{d}#0}{\\mathrm{d}x}',
      },
      {
        label: '∂f⁄∂x',
        title: 'Đạo hàm riêng (Partial Derivative)',
        latex: '\\frac{\\partial #0}{\\partial x}',
      },
      { label: '⋃ᵢⁿ', title: 'Hợp mở rộng (Big Union)', latex: '\\bigcup_{#?}^{#?} {#0}' },
      { label: '⋂ᵢⁿ', title: 'Giao mở rộng (Big Intersection)', latex: '\\bigcap_{#?}^{#?} {#0}' },
    ],
  },
  {
    id: 'matrices',
    title: 'Ma trận, Vector & Ngoặc',
    badge: '[M] x⃗ ( )',
    items: [
      {
        label: '(2×2)',
        title: 'Ma trận ngoặc tròn 2×2',
        latex: '\\begin{pmatrix} #0 & #? \\\\ #? & #? \\end{pmatrix}',
      },
      {
        label: '[2×2]',
        title: 'Ma trận ngoặc vuông 2×2',
        latex: '\\begin{bmatrix} #0 & #? \\\\ #? & #? \\end{bmatrix}',
      },
      {
        label: '|2×2|',
        title: 'Định thức 2×2 (Determinant)',
        latex: '\\begin{vmatrix} #0 & #? \\\\ #? & #? \\end{vmatrix}',
      },
      {
        label: '(3×3)',
        title: 'Ma trận ngoặc tròn 3×3',
        latex: '\\begin{pmatrix} #0 & #? & #? \\\\ #? & #? & #? \\\\ #? & #? & #? \\end{pmatrix}',
      },
      {
        label: '[3×3]',
        title: 'Ma trận ngoặc vuông 3×3',
        latex: '\\begin{bmatrix} #0 & #? & #? \\\\ #? & #? & #? \\\\ #? & #? & #? \\end{bmatrix}',
      },
      {
        label: '(2×1)',
        title: 'Vector cột 2×1',
        latex: '\\begin{pmatrix} #0 \\\\ #? \\end{pmatrix}',
      },
      {
        label: '{ hệ',
        title: 'Hệ phương trình / Hàm từng khúc (Cases)',
        latex: '\\begin{cases} #0 \\\\ #? \\end{cases}',
      },
      { label: 'a⃗', title: 'Vector (Mũi tên trên)', latex: '\\vec{#0}' },
      { label: 'AB⃗', title: 'Vector đoạn thẳng dài', latex: '\\overrightarrow{#0}' },
      { label: 'x̄', title: 'Gạch ngang trên (Overline)', latex: '\\overline{#0}' },
      { label: 'x̂', title: 'Dấu mũ (Hat)', latex: '\\hat{#0}' },
      { label: 'x̃', title: 'Dấu ngã (Tilde)', latex: '\\tilde{#0}' },
      { label: '( … )', title: 'Dấu ngoặc tròn co giãn lớn', latex: '\\left( #0 \\right)' },
      { label: '[ … ]', title: 'Dấu ngoặc vuông co giãn lớn', latex: '\\left[ #0 \\right]' },
      { label: '{ … }', title: 'Dấu ngoặc nhọn co giãn lớn', latex: '\\left\\{ #0 \\right\\}' },
      { label: '‖x‖', title: 'Chuẩn vector (Norm)', latex: '\\left\\| #0 \\right\\|' },
      { label: '⏟', title: 'Ngoặc móc dưới (Underbrace)', latex: '\\underbrace{#0}' },
      { label: '⏞', title: 'Ngoặc móc trên (Overbrace)', latex: '\\overbrace{#0}' },
      { label: '□x', title: 'Đóng khung công thức (Boxed)', latex: '\\boxed{#0}' },
    ],
  },
  {
    id: 'greek',
    title: 'Ký tự Hy Lạp',
    badge: 'α β γ Ω',
    items: [
      { label: 'α', title: 'Alpha (\\alpha)', latex: '\\alpha ' },
      { label: 'β', title: 'Beta (\\beta)', latex: '\\beta ' },
      { label: 'γ', title: 'Gamma (\\gamma)', latex: '\\gamma ' },
      { label: 'δ', title: 'Delta (\\delta)', latex: '\\delta ' },
      { label: 'ε', title: 'Epsilon (\\epsilon)', latex: '\\epsilon ' },
      { label: 'ζ', title: 'Zeta (\\zeta)', latex: '\\zeta ' },
      { label: 'η', title: 'Eta (\\eta)', latex: '\\eta ' },
      { label: 'θ', title: 'Theta (\\theta)', latex: '\\theta ' },
      { label: 'ϑ', title: 'Vartheta (\\vartheta)', latex: '\\vartheta ' },
      { label: 'ι', title: 'Iota (\\iota)', latex: '\\iota ' },
      { label: 'κ', title: 'Kappa (\\kappa)', latex: '\\kappa ' },
      { label: 'λ', title: 'Lambda (\\lambda)', latex: '\\lambda ' },
      { label: 'μ', title: 'Mu (\\mu)', latex: '\\mu ' },
      { label: 'ν', title: 'Nu (\\nu)', latex: '\\nu ' },
      { label: 'ξ', title: 'Xi (\\xi)', latex: '\\xi ' },
      { label: 'π', title: 'Pi (\\pi)', latex: '\\pi ' },
      { label: 'ϖ', title: 'Varpi (\\varpi)', latex: '\\varpi ' },
      { label: 'ρ', title: 'Rho (\\rho)', latex: '\\rho ' },
      { label: 'ϱ', title: 'Varrho (\\varrho)', latex: '\\varrho ' },
      { label: 'σ', title: 'Sigma (\\sigma)', latex: '\\sigma ' },
      { label: 'ς', title: 'Varsigma (\\varsigma)', latex: '\\varsigma ' },
      { label: 'τ', title: 'Tau (\\tau)', latex: '\\tau ' },
      { label: 'υ', title: 'Upsilon (\\upsilon)', latex: '\\upsilon ' },
      { label: 'φ', title: 'Phi (\\phi)', latex: '\\phi ' },
      { label: 'ϕ', title: 'Varphi (\\varphi)', latex: '\\varphi ' },
      { label: 'χ', title: 'Chi (\\chi)', latex: '\\chi ' },
      { label: 'ψ', title: 'Psi (\\psi)', latex: '\\psi ' },
      { label: 'ω', title: 'Omega (\\omega)', latex: '\\omega ' },
      { label: 'Γ', title: 'Gamma hoa (\\Gamma)', latex: '\\Gamma ' },
      { label: 'Δ', title: 'Delta hoa (\\Delta)', latex: '\\Delta ' },
      { label: 'Θ', title: 'Theta hoa (\\Theta)', latex: '\\Theta ' },
      { label: 'Λ', title: 'Lambda hoa (\\Lambda)', latex: '\\Lambda ' },
      { label: 'Ξ', title: 'Xi hoa (\\Xi)', latex: '\\Xi ' },
      { label: 'Π', title: 'Pi hoa (\\Pi)', latex: '\\Pi ' },
      { label: 'Σ', title: 'Sigma hoa (\\Sigma)', latex: '\\Sigma ' },
      { label: 'Υ', title: 'Upsilon hoa (\\Upsilon)', latex: '\\Upsilon ' },
      { label: 'Φ', title: 'Phi hoa (\\Phi)', latex: '\\Phi ' },
      { label: 'Ψ', title: 'Psi hoa (\\Psi)', latex: '\\Psi ' },
      { label: 'Ω', title: 'Omega hoa (\\Omega)', latex: '\\Omega ' },
    ],
  },
  {
    id: 'symbols',
    title: 'Toán tử & Ký hiệu',
    badge: '± ≤ ∞ ∈',
    items: [
      { label: '±', title: 'Cộng trừ (\\pm)', latex: '\\pm ' },
      { label: '∓', title: 'Trừ cộng (\\mp)', latex: '\\mp ' },
      { label: '×', title: 'Nhân (\\times)', latex: '\\times ' },
      { label: '÷', title: 'Chia (\\div)', latex: '\\div ' },
      { label: '⋅', title: 'Nhân chấm (\\cdot)', latex: '\\cdot ' },
      { label: '≤', title: 'Nhỏ hơn hoặc bằng (\\leq)', latex: '\\leq ' },
      { label: '≥', title: 'Lớn hơn hoặc bằng (\\geq)', latex: '\\geq ' },
      { label: '≠', title: 'Khác (\\neq)', latex: '\\neq ' },
      { label: '≈', title: 'Xấp xỉ (\\approx)', latex: '\\approx ' },
      { label: '≡', title: 'Đồng dư / Tương đương (\\equiv)', latex: '\\equiv ' },
      { label: '∼', title: 'Đồng dạng (\\sim)', latex: '\\sim ' },
      { label: '∝', title: 'Tỷ lệ thuận (\\propto)', latex: '\\propto ' },
      { label: '∞', title: 'Vô cực (\\infty)', latex: '\\infty ' },
      { label: '∂', title: 'Vi phân riêng (\\partial)', latex: '\\partial ' },
      { label: '∇', title: 'Nabla / Gradient (\\nabla)', latex: '\\nabla ' },
      { label: '∈', title: 'Thuộc (\\in)', latex: '\\in ' },
      { label: '∉', title: 'Không thuộc (\\notin)', latex: '\\notin ' },
      { label: '⊂', title: 'Tập con (\\subset)', latex: '\\subset ' },
      { label: '⊆', title: 'Tập con hoặc bằng (\\subseteq)', latex: '\\subseteq ' },
      { label: '⊃', title: 'Chứa tập (\\supset)', latex: '\\supset ' },
      { label: '⊇', title: 'Chứa hoặc bằng (\\supseteq)', latex: '\\supseteq ' },
      { label: '∪', title: 'Hợp (\\cup)', latex: '\\cup ' },
      { label: '∩', title: 'Giao (\\cap)', latex: '\\cap ' },
      { label: '∅', title: 'Tập rỗng (\\emptyset)', latex: '\\emptyset ' },
      { label: '∀', title: 'Với mọi (\\forall)', latex: '\\forall ' },
      { label: '∃', title: 'Tồn tại (\\exists)', latex: '\\exists ' },
      { label: '¬', title: 'Phủ định (\\neg)', latex: '\\neg ' },
      { label: '∧', title: 'Hội logic (\\wedge)', latex: '\\wedge ' },
      { label: '∨', title: 'Tuyển logic (\\vee)', latex: '\\vee ' },
      { label: '→', title: 'Mũi tên phải (\\to)', latex: '\\to ' },
      { label: '←', title: 'Mũi tên trái (\\leftarrow)', latex: '\\leftarrow ' },
      { label: '↔', title: 'Mũi tên hai chiều (\\leftrightarrow)', latex: '\\leftrightarrow ' },
      { label: '⇒', title: 'Suy ra (\\Rightarrow)', latex: '\\Rightarrow ' },
      { label: '⇐', title: 'Được suy ra (\\Leftarrow)', latex: '\\Leftarrow ' },
      { label: '⇔', title: 'Khi và chỉ khi (\\Leftrightarrow)', latex: '\\Leftrightarrow ' },
      { label: '⊥', title: 'Vuông góc (\\perp)', latex: '\\perp ' },
      { label: '∥', title: 'Song song (\\parallel)', latex: '\\parallel ' },
      { label: '∠', title: 'Góc (\\angle)', latex: '\\angle ' },
      { label: '△', title: 'Tam giác (\\triangle)', latex: '\\triangle ' },
      { label: '∴', title: 'Do đó (\\therefore)', latex: '\\therefore ' },
      { label: '∵', title: 'Bởi vì (\\because)', latex: '\\because ' },
      { label: '°', title: 'Độ (\\degree)', latex: '\\degree ' },
      { label: '⋯', title: 'Ba chấm giữa (\\cdots)', latex: '\\cdots ' },
      { label: '…', title: 'Ba chấm dưới (\\ldots)', latex: '\\ldots ' },
    ],
  },
]

const VIRTUAL_KEYPAD_ROWS: Array<
  Array<{ label: string; title: string; latex?: string; command?: string; accent?: boolean }>
> = [
  [
    { label: 'sin', title: 'sin(x)', latex: '\\sin\\left(#0\\right)' },
    { label: 'cos', title: 'cos(x)', latex: '\\cos\\left(#0\\right)' },
    { label: 'tan', title: 'tan(x)', latex: '\\tan\\left(#0\\right)' },
    { label: 'cot', title: 'cot(x)', latex: '\\cot\\left(#0\\right)' },
    { label: '7', title: '7', latex: '7' },
    { label: '8', title: '8', latex: '8' },
    { label: '9', title: '9', latex: '9' },
    { label: '÷', title: 'Chia', latex: '\\div ' },
    { label: '(', title: 'Mở ngoặc', latex: '(' },
    { label: ')', title: 'Đóng ngoặc', latex: ')' },
    { label: '⌫', title: 'Xóa lùi (Backspace)', command: 'deleteBackward', accent: true },
  ],
  [
    { label: 'ln', title: 'ln(x)', latex: '\\ln\\left(#0\\right)' },
    { label: 'log', title: 'log(x)', latex: '\\log\\left(#0\\right)' },
    { label: 'x²', title: 'Bình phương', latex: '#0^{2}' },
    { label: '√', title: 'Căn bậc hai', latex: '\\sqrt{#0}' },
    { label: '4', title: '4', latex: '4' },
    { label: '5', title: '5', latex: '5' },
    { label: '6', title: '6', latex: '6' },
    { label: '×', title: 'Nhân', latex: '\\times ' },
    { label: 'x', title: 'Biến x', latex: 'x' },
    { label: 'y', title: 'Biến y', latex: 'y' },
    { label: '←', title: 'Sang trái', command: 'moveToPreviousChar', accent: true },
  ],
  [
    { label: 'ᵃ⁄🄱', title: 'Phân số', latex: '\\frac{#0}{#?}' },
    { label: 'xⁿ', title: 'Số mũ', latex: '#0^{#?}' },
    { label: 'xᵢ', title: 'Chỉ số dưới', latex: '#0_{#?}' },
    { label: 'π', title: 'Số Pi', latex: '\\pi ' },
    { label: '1', title: '1', latex: '1' },
    { label: '2', title: '2', latex: '2' },
    { label: '3', title: '3', latex: '3' },
    { label: '−', title: 'Trừ', latex: '-' },
    { label: 'z', title: 'Biến z', latex: 'z' },
    { label: 'n', title: 'Biến n', latex: 'n' },
    { label: '→', title: 'Sang phải', command: 'moveToNextChar', accent: true },
  ],
  [
    { label: '∫', title: 'Tích phân', latex: '\\int_{#?}^{#?} {#0}\\,\\mathrm{d}x' },
    { label: '∑', title: 'Tổng Sigma', latex: '\\sum_{#?}^{#?} {#0}' },
    { label: 'lim', title: 'Giới hạn', latex: '\\lim_{x \\to #?} {#0}' },
    { label: '∞', title: 'Vô cực', latex: '\\infty ' },
    { label: '0', title: '0', latex: '0' },
    { label: '.', title: 'Dấu chấm thập phân', latex: '.' },
    { label: '=', title: 'Dấu bằng', latex: ' = ' },
    { label: '+', title: 'Cộng', latex: '+' },
    { label: 'a', title: 'Biến a', latex: 'a' },
    { label: 'b', title: 'Biến b', latex: 'b' },
    { label: 'Xóa', title: 'Xóa toàn bộ', command: 'clearAll', accent: true },
  ],
]

function clampRange(
  editor: Editor,
  range?: { from: number; to: number },
): { from: number; to: number } | undefined {
  if (!range) return undefined
  const max = editor.state.doc.content.size
  const from = Math.max(0, Math.min(range.from, max))
  const to = Math.max(from, Math.min(range.to, max))
  return { from, to }
}

/** Build an equation block from LaTeX and insert it (protected block, genXml goes through the save path) */
export function insertEquationFromLatex(
  editor: Editor,
  latex: string,
  range?: { from: number; to: number },
  sizeHalfPoints?: number,
): void {
  const resolvedSize = resolveEquationSizeHalfPoints(editor, range?.from, sizeHalfPoints)
  if (!editor.schema.nodes.docProtected) {
    insertInlineEquationFromLatex(editor, latex, range, resolvedSize)
    return
  }
  const targetRange = clampRange(editor, range)
  const chain = editor
    .chain()
    .focus()
    .command(({ tr }) => {
      closeHistory(tr)
      return true
    })
  const nodeJson = equationBlockJson(latex, { sizeHalfPoints: resolvedSize })
  if (targetRange) {
    chain.insertContentAt(targetRange, nodeJson).run()
  } else {
    chain.insertContent(nodeJson).run()
  }
}

/** Insert an inline equation at the cursor that flows with the text */
export function insertInlineEquationFromLatex(
  editor: Editor,
  latex: string,
  range?: { from: number; to: number },
  sizeHalfPoints?: number,
): void {
  const resolvedSize = resolveEquationSizeHalfPoints(editor, range?.from, sizeHalfPoints)
  const targetRange = clampRange(editor, range)
  const chain = editor
    .chain()
    .focus()
    .command(({ tr }) => {
      closeHistory(tr)
      return true
    })
  const nodeJson = inlineEquationNodeJson(latex, { sizeHalfPoints: resolvedSize })
  if (targetRange) {
    chain.insertContentAt(targetRange, nodeJson).run()
  } else {
    chain.insertContent(nodeJson).run()
  }
}

/** Equation re-edit target (inline = inline node; block = standalone protected equation block) */
export interface MathEditTarget {
  pos: number
  latex: string
  kind: 'inline' | 'block'
}

/** MathML preview (returns null with an error message when the LaTeX is invalid) */
function previewOf(latex: string): { mathml: string; omml: string } | { error: string } | null {
  const normalized = normalizeMathLiveLatex(latex)
  if (!normalized) return null
  try {
    const omml = latexToOmml(normalized)
    const mathml = ommlToMathML(`<m:oMath>${omml}</m:oMath>`)
    return mathml ? { mathml, omml } : { error: t('appPreviewUnavailable') }
  } catch (e) {
    return { error: e instanceof Error ? e.message : String(e) }
  }
}

/**
 * Visual Formula Editor Modal powered by MathLive (100% offline) + MathType toolbar
 * and virtual keyboard. Supports both inserting new equations and double-click editing.
 */
export function EquationModal({
  editor,
  onClose,
  editTarget,
  defaultSizeHalfPoints,
}: {
  editor: Editor
  onClose: () => void
  /** When provided, "re-edit equation" mode: update that node instead of inserting */
  editTarget?: MathEditTarget
  defaultSizeHalfPoints?: number
}) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [latex, setLatex] = useState(() => normalizeMathLiveLatex(editTarget?.latex ?? ''))
  const [inline, setInline] = useState(editTarget?.kind === 'inline')
  const [activeTab, setActiveTab] = useState<ToolbarCategoryId>('structures')
  const [showVirtualKeyboard, setShowVirtualKeyboard] = useState(true)
  const [showLatexSource, setShowLatexSource] = useState(false)

  // Remember the cursor selection at the moment the modal was opened so inserting
  // after interacting with the modal lands at the exact cursor position.
  const savedSelectionRef = useRef<{ from: number; to: number }>({
    from: editor.state.selection.from,
    to: editor.state.selection.to,
  })
  const mathfieldHostRef = useRef<HTMLDivElement | null>(null)
  const mathfieldRef = useRef<MathfieldElement | null>(null)
  const syncingFromReactRef = useRef(false)

  const preview = useMemo(() => previewOf(latex), [latex])
  const canInsert = preview !== null && 'mathml' in preview

  const insert = useCallback(() => {
    const currentLatex = normalizeMathLiveLatex(mathfieldRef.current?.value ?? latex)
    const currentPreview = previewOf(currentLatex)
    if (!currentPreview || !('mathml' in currentPreview) || !editor.isEditable) return

    if (editTarget) {
      const node = editor.state.doc.nodeAt(editTarget.pos)
      if (editTarget.kind === 'inline' && node?.type.name === 'docInlineMath') {
        const prevSize =
          typeof node.attrs.sizeHalfPoints === 'number'
            ? node.attrs.sizeHalfPoints
            : resolveEquationSizeHalfPoints(editor, editTarget.pos, defaultSizeHalfPoints)
        const next = inlineEquationNodeJson(currentLatex, {
          sizeHalfPoints: prevSize,
          display: Boolean(node.attrs.display),
        })
        editor.view.dispatch(
          closeHistory(
            editor.state.tr.setNodeMarkup(editTarget.pos, undefined, {
              ...node.attrs,
              ...next.attrs,
            }),
          ),
        )
      } else if (editTarget.kind === 'block' && node?.type.name === 'docProtected') {
        const prevFormula = (node.attrs.formulaDisplay as FormulaDisplay | null) ?? undefined
        const prevSize =
          typeof prevFormula?.sizeHalfPoints === 'number'
            ? prevFormula.sizeHalfPoints
            : resolveEquationSizeHalfPoints(editor, editTarget.pos, defaultSizeHalfPoints)
        const next = editor.schema.nodeFromJSON(
          equationBlockJson(currentLatex, {
            align: prevFormula?.align,
            sizeHalfPoints: prevSize,
          }),
        )
        editor.view.dispatch(
          closeHistory(
            editor.state.tr.replaceWith(editTarget.pos, editTarget.pos + node.nodeSize, next),
          ),
        )
      }
    } else {
      const sizeHalfPoints = resolveEquationSizeHalfPoints(
        editor,
        savedSelectionRef.current.from,
        defaultSizeHalfPoints,
      )
      if (inline) {
        insertInlineEquationFromLatex(
          editor,
          currentLatex,
          savedSelectionRef.current,
          sizeHalfPoints,
        )
      } else {
        insertEquationFromLatex(editor, currentLatex, savedSelectionRef.current, sizeHalfPoints)
      }
    }
    onClose()
  }, [defaultSizeHalfPoints, editTarget, editor, inline, latex, onClose])

  const insertRef = useRef(insert)
  useEffect(() => {
    insertRef.current = insert
  }, [insert])

  const onCloseRef = useRef(onClose)
  useEffect(() => {
    onCloseRef.current = onClose
  }, [onClose])

  // Mount MathLive MathfieldElement inside the visual editor container
  useEffect(() => {
    const host = mathfieldHostRef.current
    if (!host) return

    let mf: MathfieldElement
    try {
      mf = new MathfieldElement()
    } catch {
      return
    }

    mf.className = 'dt-mathlive-field'
    // MathLive disables pointer hit-testing and selection when inherited user-select is 'none'
    // (e.g., when EquationModal is mounted inside .ribbon). Ensure text selection is enabled
    // before appending so connectedCallback() attaches pointer listeners.
    mf.style.userSelect = 'text'
    mf.style.setProperty('-webkit-user-select', 'text')
    mf.style.pointerEvents = 'auto'
    mf.defaultMode = 'math'
    mf.smartFence = true
    mf.smartSuperscript = true
    mf.removeExtraneousParentheses = false
    mf.mathVirtualKeyboardPolicy = 'manual'
    mf.value = normalizeMathLiveLatex(editTarget?.latex ?? '')

    const onInput = () => {
      if (syncingFromReactRef.current) return
      setLatex(mf.value)
    }

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault()
        e.stopPropagation()
        insertRef.current()
      } else if (e.key === 'Escape') {
        e.preventDefault()
        e.stopPropagation()
        onCloseRef.current()
      }
    }

    mf.addEventListener('input', onInput)
    mf.addEventListener('keydown', onKeyDown, true)
    host.innerHTML = ''
    host.appendChild(mf)
    mathfieldRef.current = mf

    const focusTimer = setTimeout(() => {
      try {
        mf.focus()
      } catch {
        // Ignore in headless test environments
      }
    }, 20)

    return () => {
      clearTimeout(focusTimer)
      mf.removeEventListener('input', onInput)
      mf.removeEventListener('keydown', onKeyDown, true)
      try {
        window.mathVirtualKeyboard?.hide?.()
      } catch {
        // Ignore
      }
      if (host.contains(mf)) host.removeChild(mf)
      mathfieldRef.current = null
    }
  }, [editTarget?.latex])

  // Keep MathfieldElement synced when user types in the raw LaTeX source field
  const handleLatexInputChange = (nextValue: string) => {
    setLatex(nextValue)
    const mf = mathfieldRef.current
    if (mf && mf.value !== nextValue) {
      syncingFromReactRef.current = true
      try {
        mf.value = nextValue
      } finally {
        syncingFromReactRef.current = false
      }
    }
  }

  // Insert a MathType template or symbol at the current cursor in MathfieldElement
  const insertSnippet = (snippetLatex: string) => {
    const mf = mathfieldRef.current
    if (mf && typeof mf.insert === 'function') {
      mf.focus()
      mf.insert(snippetLatex, {
        format: 'latex',
        selectionMode: 'placeholder',
      })
      setLatex(mf.value)
      return
    }
    const clean = snippetLatex.replace(/#0|#\?/g, '')
    handleLatexInputChange(latex + clean)
  }

  const runMathCommand = (cmd: string) => {
    const mf = mathfieldRef.current
    if (!mf) return
    if (cmd === 'clearAll') {
      handleLatexInputChange('')
      mf.focus()
      return
    }
    mf.focus()
    try {
      mf.executeCommand(cmd as never)
      setLatex(mf.value)
    } catch {
      // Ignore unsupported command in fallback mode
    }
  }

  const activeCategory =
    MATHTYPE_TOOLBAR_CATEGORIES.find((c) => c.id === activeTab) ?? MATHTYPE_TOOLBAR_CATEGORIES[0]!

  return (
    <div
      className="modal-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal equation-modal dt-mathlive-modal">
        <div className="dt-mathlive-header">
          <div>
            <h2>
              {editTarget ? 'Chỉnh sửa công thức toán học (MathLive)' : t('appInsertEquation')}
            </h2>
            <p className="dt-mathlive-subtitle">
              Soạn thảo trực quan chuẩn MathType • Hoạt động ngoại tuyến 100% • Xuất chuẩn m:oMath
            </p>
          </div>
          <div className="dt-mathlive-header-tools">
            <button
              type="button"
              className={`dt-mathlive-toggle-btn ${showVirtualKeyboard ? 'is-active' : ''}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setShowVirtualKeyboard((v) => !v)}
              title="Bật/tắt bàn phím toán học ảo"
            >
              ⌨ Bàn phím ảo
            </button>
            <button
              type="button"
              className={`dt-mathlive-toggle-btn ${showLatexSource ? 'is-active' : ''}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setShowLatexSource((v) => !v)}
              title="Hiện/ẩn mã nguồn LaTeX"
            >
              {'{ }'} LaTeX
            </button>
          </div>
        </div>

        {/* MathType Category Tabs */}
        <div className="dt-mathtype-tabs" role="tablist">
          {MATHTYPE_TOOLBAR_CATEGORIES.map((cat) => (
            <button
              key={cat.id}
              type="button"
              role="tab"
              aria-selected={activeTab === cat.id}
              className={`dt-mathtype-tab ${activeTab === cat.id ? 'is-active' : ''}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setActiveTab(cat.id)}
            >
              <span className="dt-mathtype-tab-badge">{cat.badge}</span>
              <span className="dt-mathtype-tab-title">{cat.title}</span>
            </button>
          ))}
        </div>

        {/* MathType Symbol & Structure Palette */}
        <div className="dt-mathtype-palette" role="tabpanel">
          {activeCategory.items.map((item, idx) => (
            <button
              key={`${activeCategory.id}-${idx}`}
              type="button"
              className="dt-mathtype-btn"
              title={item.title}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => insertSnippet(item.latex)}
            >
              {item.label}
            </button>
          ))}
        </div>

        {/* Visual MathLive Editor Surface */}
        <div className="dt-mathlive-editor-wrap">
          <div className="dt-mathlive-editor-label">
            <span>
              Khung soạn thảo trực quan (Nhấn Enter để {editTarget ? 'cập nhật' : 'chèn'})
            </span>
            <div className="dt-mathlive-quick-actions">
              <button
                type="button"
                className="dt-mathlive-mini-btn"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => runMathCommand('undo')}
                title="Hoàn tác (Undo)"
              >
                ↶ Hoàn tác
              </button>
              <button
                type="button"
                className="dt-mathlive-mini-btn"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => runMathCommand('redo')}
                title="Làm lại (Redo)"
              >
                ↷ Làm lại
              </button>
              <button
                type="button"
                className="dt-mathlive-mini-btn"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => runMathCommand('clearAll')}
                title="Xóa trống công thức"
              >
                ✕ Xóa
              </button>
            </div>
          </div>
          <div
            ref={mathfieldHostRef}
            className="dt-mathlive-host"
            onMouseDown={(e) => {
              if (e.target === e.currentTarget) {
                e.preventDefault()
                mathfieldRef.current?.focus()
              }
            }}
          />
        </div>

        {/* Built-in Offline Virtual Keypad */}
        {showVirtualKeyboard && (
          <div className="dt-mathlive-keypad" aria-label="Bàn phím toán học ảo">
            {VIRTUAL_KEYPAD_ROWS.map((row, rIdx) => (
              <div key={rIdx} className="dt-mathlive-keypad-row">
                {row.map((key, kIdx) => (
                  <button
                    key={kIdx}
                    type="button"
                    className={`dt-mathlive-key ${key.accent ? 'is-accent' : ''}`}
                    title={key.title}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      if (key.command) runMathCommand(key.command)
                      else if (key.latex) insertSnippet(key.latex)
                    }}
                  >
                    {key.label}
                  </button>
                ))}
              </div>
            ))}
          </div>
        )}

        {/* Synchronized LaTeX Source Input (Collapsible) */}
        {showLatexSource && (
          <label className="dt-mathlive-latex-label">
            <span>Mã LaTeX (đồng bộ 2 chiều với công thức)</span>
            <input
              value={latex}
              onChange={(e) => handleLatexInputChange(e.target.value)}
              placeholder={t('appLatexPlaceholder')}
              onKeyDown={(e) => e.key === 'Enter' && insert()}
            />
          </label>
        )}

        {/* Word m:oMath / MathML Preview */}
        <div className="equation-preview dt-mathlive-preview">
          {preview === null && (
            <span className="equation-preview-hint">{t('appLatexPreviewHint')}</span>
          )}
          {preview !== null && 'error' in preview && (
            <span className="equation-preview-error">{preview.error}</span>
          )}
          {preview !== null && 'mathml' in preview && (
            <span dangerouslySetInnerHTML={{ __html: preview.mathml }} />
          )}
        </div>

        <div className="dt-mathlive-footer">
          {!editTarget ? (
            <label className="equation-inline-toggle">
              <input
                type="checkbox"
                checked={inline}
                onChange={(e) => setInline(e.target.checked)}
              />
              {t('appInlineEquationToggle')}
            </label>
          ) : (
            <span className="dt-mathlive-omath-badge">✓ Chuẩn Microsoft Word XML (m:oMath)</span>
          )}
          <div className="modal-actions">
            <button type="button" className="btn-ghost" onClick={onClose}>
              {t('appCancel')}
            </button>
            <button type="button" className="btn-primary" disabled={!canInsert} onClick={insert}>
              {editTarget ? 'Cập nhật' : t('appInsert')}
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}

/** Built-in equation gallery (ribbon Equation ▾ dropdown), with MathML thumbnail previews */
export function EquationGallery({
  editor,
  onPick,
  onCustom,
  defaultSizeHalfPoints,
}: {
  editor: Editor
  onPick: () => void
  onCustom: () => void
  defaultSizeHalfPoints?: number
}) {
  const { t } = useI18n()
  return (
    <div data-rb-panel="" className="equation-gallery">
      {BUILTIN_EQUATIONS.map((eq) => {
        const preview = previewOf(eq.latex)
        return (
          <button
            key={eq.nameKey}
            className="equation-gallery-item"
            data-tip={t(eq.nameKey)}
            onClick={() => {
              const sizeHalfPoints = resolveEquationSizeHalfPoints(
                editor,
                editor.state.selection.from,
                defaultSizeHalfPoints,
              )
              insertEquationFromLatex(editor, eq.latex, undefined, sizeHalfPoints)
              onPick()
            }}
          >
            <span className="equation-gallery-name">{t(eq.nameKey)}</span>
            {preview !== null && 'mathml' in preview && (
              <span
                className="equation-gallery-preview"
                dangerouslySetInnerHTML={{ __html: preview.mathml }}
              />
            )}
          </button>
        )
      })}
      <button className="equation-gallery-custom" onClick={onCustom}>
        {t('appInsertNewEquation')}
      </button>
    </div>
  )
}
