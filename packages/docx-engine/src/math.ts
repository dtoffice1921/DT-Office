import {
  attrsOf,
  childrenOf,
  escapeXmlAttr,
  escapeXmlText,
  findChild,
  findChildren,
  nameOf,
  textOf,
  xmlParser,
  type XNode,
} from './xml-utils'

/**
 * OMML (Office Math Markup) <-> display / authoring support.
 *
 * - ommlFragmentsOf: pull the <m:oMath> fragments out of a paragraph
 * - ommlToMathML: convert OMML to MathML Core for native Chromium rendering
 * - latexToOmml: build OMML from a practical LaTeX subset (insert dialog / gallery)
 */

// ---- fragment extraction ----

/** all <m:oMath> fragments of a paragraph, in document order (oMathPara unwrapped) */
export function ommlFragmentsOf(paragraphXml: string): string[] {
  // `(?=[\s>])` keeps <m:oMathPara> from matching; oMath never nests
  const re = /<m:oMath(?=[\s>])(?:\s[^>]*)?>[\s\S]*?<\/m:oMath>/g
  return paragraphXml.match(re) ?? []
}

/** a trailing <m:r><w:br/></m:r>: Word's manual line break inside a math zone */
export function ommlEndsWithBreak(ommlXml: string): boolean {
  return /<w:br\b[^>]*\/>\s*<\/m:r>\s*<\/m:oMath>\s*$/.test(ommlXml)
}

/** visible <m:t> leaf texts in document order (the editable formula tokens) */
export function mathTokensOf(xml: string): string[] {
  const tokens: string[] = []
  const re = /<m:t(?:\s[^>]*)?>([\s\S]*?)<\/m:t>/g
  let match: RegExpExecArray | null
  while ((match = re.exec(xml)) !== null) {
    tokens.push(
      match[1]
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&'),
    )
  }
  return tokens
}

// ---- OMML -> MathML ----

/**
 * MathML Core markup for one or more <m:oMath> fragments (they may be passed
 * concatenated). Returns '' when nothing convertible is found.
 */
export function ommlToMathML(ommlXml: string): string {
  const fragments = ommlFragmentsOf(ommlXml)
  const sources = fragments.length > 0 ? fragments : [ommlXml]
  const parts: string[] = []
  for (const source of sources) {
    let parsed: XNode[]
    try {
      parsed = xmlParser.parse(source) as XNode[]
    } catch {
      continue
    }
    const root = parsed.find((n) => nameOf(n) === 'm:oMath')
    if (!root) continue
    const body = mmlChildren(childrenOf(root))
    if (body) parts.push(`<math display="block" displaystyle="true"><mrow>${body}</mrow></math>`)
  }
  return parts.join('')
}

/** child elements that are content (skip m:*Pr property bags and #text glue) */
function contentChildren(node: XNode): XNode[] {
  return childrenOf(node).filter((c) => {
    const name = nameOf(c)
    return !!name && !name.endsWith('Pr')
  })
}

function mmlChildren(nodes: XNode[]): string {
  return nodes.map(mmlOf).join('')
}

/** m:e (or m:num/m:den/...) container -> mrow content */
function mmlSlot(parent: XNode, name: string): string {
  const slot = findChild(parent, name)
  if (!slot) return '<mrow></mrow>'
  return `<mrow>${mmlChildren(contentChildren(slot))}</mrow>`
}

function propVal(node: XNode, prName: string, childName: string): string | undefined {
  const pr = findChild(node, prName)
  if (!pr) return undefined
  const child = findChild(pr, childName)
  if (!child) return undefined
  return attrsOf(child)['m:val']
}

function propOn(node: XNode, prName: string, childName: string): boolean {
  const val = propVal(node, prName, childName)
  return val !== undefined && !['0', 'false', 'off'].includes(val.toLowerCase())
}

function mo(ch: string, extra = ''): string {
  return `<mo${extra}>${escapeXmlText(ch)}</mo>`
}

function mmlOf(node: XNode): string {
  switch (nameOf(node)) {
    case 'm:r':
      return runToMml(node)
    case 'm:f': {
      const type = propVal(node, 'm:fPr', 'm:type')
      const attrs =
        type === 'noBar'
          ? ' linethickness="0"'
          : type === 'lin' || type === 'skw'
            ? ' bevelled="true"'
            : ''
      return `<mfrac${attrs}>${mmlSlot(node, 'm:num')}${mmlSlot(node, 'm:den')}</mfrac>`
    }
    case 'm:sSup':
      return `<msup>${mmlSlot(node, 'm:e')}${mmlSlot(node, 'm:sup')}</msup>`
    case 'm:sSub':
      return `<msub>${mmlSlot(node, 'm:e')}${mmlSlot(node, 'm:sub')}</msub>`
    case 'm:sSubSup':
      return `<msubsup>${mmlSlot(node, 'm:e')}${mmlSlot(node, 'm:sub')}${mmlSlot(node, 'm:sup')}</msubsup>`
    case 'm:sPre':
      return (
        '<mmultiscripts>' +
        mmlSlot(node, 'm:e') +
        '<mprescripts/>' +
        mmlSlot(node, 'm:sub') +
        mmlSlot(node, 'm:sup') +
        '</mmultiscripts>'
      )
    case 'm:rad': {
      const inner = mmlSlot(node, 'm:e')
      if (propOn(node, 'm:radPr', 'm:degHide') || !findChild(node, 'm:deg')) {
        return `<msqrt>${inner}</msqrt>`
      }
      return `<mroot>${inner}${mmlSlot(node, 'm:deg')}</mroot>`
    }
    case 'm:d': {
      const beg = propVal(node, 'm:dPr', 'm:begChr') ?? '('
      const end = propVal(node, 'm:dPr', 'm:endChr') ?? ')'
      const sep = propVal(node, 'm:dPr', 'm:sepChr') ?? '|'
      const slots = childrenOf(node).filter((c) => nameOf(c) === 'm:e')
      const body = slots
        .map((slot) => `<mrow>${mmlChildren(contentChildren(slot))}</mrow>`)
        .join(sep ? mo(sep) : '')
      const open = beg ? mo(beg, ' stretchy="true"') : ''
      const close = end ? mo(end, ' stretchy="true"') : ''
      return `<mrow>${open}${body}${close}</mrow>`
    }
    case 'm:nary': {
      const chr = propVal(node, 'm:naryPr', 'm:chr') ?? '\u222B'
      const limLoc = propVal(node, 'm:naryPr', 'm:limLoc') ?? 'undOvr'
      const subHide = propOn(node, 'm:naryPr', 'm:subHide')
      const supHide = propOn(node, 'm:naryPr', 'm:supHide')
      const op = mo(chr, ' stretchy="false"')
      let scripted = op
      if (!subHide && !supHide) {
        const tag = limLoc === 'undOvr' ? 'munderover' : 'msubsup'
        scripted = `<${tag}>${op}${mmlSlot(node, 'm:sub')}${mmlSlot(node, 'm:sup')}</${tag}>`
      } else if (!subHide) {
        const tag = limLoc === 'undOvr' ? 'munder' : 'msub'
        scripted = `<${tag}>${op}${mmlSlot(node, 'm:sub')}</${tag}>`
      } else if (!supHide) {
        const tag = limLoc === 'undOvr' ? 'mover' : 'msup'
        scripted = `<${tag}>${op}${mmlSlot(node, 'm:sup')}</${tag}>`
      }
      return `<mrow>${scripted}${mmlSlot(node, 'm:e')}</mrow>`
    }
    case 'm:func':
      return `<mrow>${mmlSlot(node, 'm:fName')}<mo>\u2061</mo>${mmlSlot(node, 'm:e')}</mrow>`
    case 'm:limLow':
      return `<munder>${mmlSlot(node, 'm:e')}${mmlSlot(node, 'm:lim')}</munder>`
    case 'm:limUpp':
      return `<mover>${mmlSlot(node, 'm:e')}${mmlSlot(node, 'm:lim')}</mover>`
    case 'm:acc': {
      const chr = propVal(node, 'm:accPr', 'm:chr') ?? '\u0302'
      return `<mover accent="true">${mmlSlot(node, 'm:e')}${mo(chr)}</mover>`
    }
    case 'm:bar': {
      const pos = propVal(node, 'm:barPr', 'm:pos') ?? 'bot'
      const line = pos === 'top' ? '\u00AF' : '\u005F'
      const tag = pos === 'top' ? 'mover' : 'munder'
      return `<${tag}>${mmlSlot(node, 'm:e')}${mo(line, ' stretchy="true"')}</${tag}>`
    }
    case 'm:groupChr': {
      const chr = propVal(node, 'm:groupChrPr', 'm:chr') ?? '\u23DF'
      const pos = propVal(node, 'm:groupChrPr', 'm:pos') ?? 'bot'
      const tag = pos === 'top' ? 'mover' : 'munder'
      return `<${tag}>${mmlSlot(node, 'm:e')}${mo(chr, ' stretchy="true"')}</${tag}>`
    }
    case 'm:m': {
      const jc = attrsOf(
        findChild(
          findChild(
            findChild(findChild(findChild(node, 'm:mPr') ?? {}, 'm:mcs') ?? {}, 'm:mc') ?? {},
            'm:mcPr',
          ) ?? {},
          'm:mcJc',
        ) ?? {},
      )['m:val']
      // MathML Core has no columnalign: the UA centers mtd content, so the
      // alignment (and the inset on that side) is CSS on each cell
      const cellAttrs =
        jc === 'left' || jc === 'right' ? ` style="text-align:${jc};padding-${jc}:0"` : ''
      const rows = childrenOf(node)
        .filter((c) => nameOf(c) === 'm:mr')
        .map((row) => {
          const cells = childrenOf(row)
            .filter((c) => nameOf(c) === 'm:e')
            .map(
              (cell) => `<mtd${cellAttrs}><mrow>${mmlChildren(contentChildren(cell))}</mrow></mtd>`,
            )
            .join('')
          return `<mtr>${cells}</mtr>`
        })
        .join('')
      return `<mtable>${rows}</mtable>`
    }
    case 'm:eqArr': {
      const rows = childrenOf(node)
        .filter((c) => nameOf(c) === 'm:e')
        .map((row) => `<mtr><mtd><mrow>${mmlChildren(contentChildren(row))}</mrow></mtd></mtr>`)
        .join('')
      return `<mtable>${rows}</mtable>`
    }
    case 'm:borderBox': {
      // MathML Core has no menclose; the frame is CSS on the row
      const sides = (['Top', 'Right', 'Bot', 'Left'] as const)
        .filter((side) => !propOn(node, 'm:borderBoxPr', `m:hide${side}`))
        .map((side) => `border-${side === 'Bot' ? 'bottom' : side.toLowerCase()}:0.06em solid`)
      const style = sides.length ? ` style="${sides.join(';')};padding:0.15em"` : ''
      return `<mrow${style}>${mmlChildren(contentChildren(findChild(node, 'm:e') ?? {}))}</mrow>`
    }
    case 'm:box':
    case 'm:phant':
      return mmlSlot(node, 'm:e')
    case 'm:t':
      return runTextToMml(textOf(node), false)
    case undefined:
      return ''
    default:
      // unknown structure: render its content children so nothing disappears
      return mmlChildren(contentChildren(node))
  }
}

function runToMml(run: XNode): string {
  const sty = propVal(run, 'm:rPr', 'm:sty')
  const plain = sty === 'p' || !!findChild(findChild(run, 'm:rPr') ?? {}, 'm:nor')
  let out = ''
  for (const child of childrenOf(run)) {
    if (nameOf(child) === 'm:t') out += runTextToMml(textOf(child), plain)
  }
  return out
}

const OPERATOR_CHARS = new Set('+-−=<>±∓×÷·⋅∙*/!%&|,;:()[]{}′″∞→←↔⇒⇐⇔⟹⟸⟺⟶⟵⟷∈∉⊂⊃∪∩∀∃∧∨¬≤≥≠≈≡∼∝⊥∥°∂∇')

function isWordInternalSep(chars: string[], index: number): boolean {
  const ch = chars[index]
  if (ch !== '-' && ch !== '/') return false
  const prev = index > 0 ? chars[index - 1] : ''
  const next = index + 1 < chars.length ? chars[index + 1] : ''
  return /\p{L}/u.test(prev) && /\p{L}/u.test(next)
}

/** classify a text run into mn / mi / mo / mtext tokens */
function runTextToMml(text: string, plain: boolean): string {
  if (text === '') return ''
  let out = ''
  let i = 0
  const chars = [...text]
  if (plain) {
    let plainBuf = ''
    const flushPlain = () => {
      if (!plainBuf) return
      // a lone plain letter would otherwise take the italic single-char mi default
      out += `<mi${[...plainBuf].length === 1 ? ' mathvariant="normal"' : ''}>${escapeXmlText(plainBuf)}</mi>`
      plainBuf = ''
    }
    while (i < chars.length) {
      const ch = chars[i]
      const next = i + 1 < chars.length ? chars[i + 1] : ''
      if (plainBuf.trim() === '' && (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(next)))) {
        flushPlain()
        let num = ''
        while (i < chars.length && /[0-9.]/.test(chars[i])) num += chars[i++]
        out += `<mn>${num}</mn>`
      } else if (OPERATOR_CHARS.has(ch) && !isWordInternalSep(chars, i)) {
        flushPlain()
        const glyph = ch === '-' ? '\u2212' : ch
        out += '()[]{}|'.includes(ch) ? mo(ch, ' stretchy="false"') : mo(glyph)
        i++
      } else {
        plainBuf += ch
        i++
      }
    }
    flushPlain()
    return out
  }
  while (i < chars.length) {
    const ch = chars[i]
    if (/[0-9.]/.test(ch)) {
      let num = ''
      while (i < chars.length && /[0-9.]/.test(chars[i])) num += chars[i++]
      out += `<mn>${num}</mn>`
    } else if (/[A-Za-z\u0370-\u03FF\u{1D400}-\u{1D7FF}]/u.test(ch)) {
      out += `<mi>${escapeXmlText(ch)}</mi>`
      i++
    } else if (ch === ' ') {
      i++
    } else if (OPERATOR_CHARS.has(ch)) {
      // parens inside a plain run are literal characters; only m:d wraps
      // (explicit delimiters) may stretch; Word draws a math hyphen-minus as
      // a real minus sign
      const glyph = ch === '-' ? '\u2212' : ch
      out += '()[]{}|'.includes(ch) ? mo(ch, ' stretchy="false"') : mo(glyph)
      i++
    } else {
      out += `<mtext>${escapeXmlText(ch)}</mtext>`
      i++
    }
  }
  return out
}

// ---- LaTeX subset -> OMML ----

const LATEX_SYMBOLS: Record<string, string> = {
  alpha: 'α',
  beta: 'β',
  gamma: 'γ',
  delta: 'δ',
  epsilon: 'ε',
  varepsilon: 'ε',
  zeta: 'ζ',
  eta: 'η',
  theta: 'θ',
  vartheta: 'ϑ',
  iota: 'ι',
  kappa: 'κ',
  lambda: 'λ',
  mu: 'μ',
  nu: 'ν',
  xi: 'ξ',
  pi: 'π',
  rho: 'ρ',
  sigma: 'σ',
  tau: 'τ',
  upsilon: 'υ',
  phi: 'φ',
  varphi: 'ϕ',
  chi: 'χ',
  psi: 'ψ',
  omega: 'ω',
  Gamma: 'Γ',
  Delta: 'Δ',
  Theta: 'Θ',
  Lambda: 'Λ',
  Xi: 'Ξ',
  Pi: 'Π',
  Sigma: 'Σ',
  Upsilon: 'Υ',
  Phi: 'Φ',
  Psi: 'Ψ',
  Omega: 'Ω',
  infty: '∞',
  pm: '±',
  mp: '∓',
  times: '×',
  div: '÷',
  cdot: '⋅',
  ast: '*',
  le: '≤',
  leq: '≤',
  ge: '≥',
  geq: '≥',
  ne: '≠',
  neq: '≠',
  approx: '≈',
  equiv: '≡',
  sim: '∼',
  propto: '∝',
  to: '→',
  rightarrow: '→',
  leftarrow: '←',
  leftrightarrow: '↔',
  Rightarrow: '⇒',
  Leftarrow: '⇐',
  Leftrightarrow: '⇔',
  partial: '∂',
  nabla: '∇',
  in: '∈',
  notin: '∉',
  subset: '⊂',
  supset: '⊃',
  subseteq: '⊆',
  supseteq: '⊇',
  cup: '∪',
  cap: '∩',
  forall: '∀',
  exists: '∃',
  wedge: '∧',
  vee: '∨',
  neg: '¬',
  angle: '∠',
  perp: '⊥',
  parallel: '∥',
  ldots: '…',
  cdots: '⋯',
  vdots: '⋮',
  ddots: '⋱',
  prime: '′',
  circ: '∘',
  degree: '°',
  bullet: '∙',
  star: '⋆',
  emptyset: '∅',
  hbar: 'ℏ',
  ell: 'ℓ',
  Re: 'ℜ',
  Im: 'ℑ',
  aleph: 'ℵ',
  therefore: '∴',
  because: '∵',
  varpi: 'ϖ',
  varsigma: 'ς',
  varrho: 'ϱ',
  varkappa: 'ϰ',
}

const LATEX_FUNCTIONS = new Set([
  'sin',
  'cos',
  'tan',
  'cot',
  'sec',
  'csc',
  'sinh',
  'cosh',
  'tanh',
  'coth',
  'arcsin',
  'arccos',
  'arctan',
  'ln',
  'log',
  'exp',
  'max',
  'min',
  'sup',
  'inf',
  'arg',
  'det',
  'gcd',
  'deg',
  'dim',
  'ker',
  'mod',
])

const NARY_OPS: Record<string, { chr: string; limLoc: 'undOvr' | 'subSup' }> = {
  sum: { chr: '∑', limLoc: 'undOvr' },
  prod: { chr: '∏', limLoc: 'undOvr' },
  coprod: { chr: '∐', limLoc: 'undOvr' },
  bigcup: { chr: '⋃', limLoc: 'undOvr' },
  bigcap: { chr: '⋂', limLoc: 'undOvr' },
  int: { chr: '∫', limLoc: 'undOvr' },
  iint: { chr: '∬', limLoc: 'undOvr' },
  iiint: { chr: '∭', limLoc: 'undOvr' },
  oint: { chr: '∮', limLoc: 'undOvr' },
}

const ACCENT_CHARS: Record<string, string> = {
  hat: '\u0302',
  widehat: '\u0302',
  bar: '\u0304',
  vec: '\u20D7',
  overrightarrow: '\u20D7',
  overleftarrow: '\u20D6',
  overleftrightarrow: '\u20E1',
  dot: '\u0307',
  ddot: '\u0308',
  dddot: '\u20DB',
  tilde: '\u0303',
  widetilde: '\u0303',
  check: '\u030C',
  breve: '\u0306',
}

const MATRIX_DELIMS: Record<string, { beg: string; end: string } | null> = {
  matrix: null,
  aligned: null,
  gathered: null,
  split: null,
  array: null,
  smallmatrix: null,
  pmatrix: { beg: '(', end: ')' },
  bmatrix: { beg: '[', end: ']' },
  Bmatrix: { beg: '{', end: '}' },
  vmatrix: { beg: '|', end: '|' },
  Vmatrix: { beg: '‖', end: '‖' },
  cases: { beg: '{', end: '' },
  rcases: { beg: '', end: '}' },
}

const EXTRA_LATEX_SYMBOLS: Record<string, string> = {
  exponentialE: 'e',
  imaginaryI: 'i',
  lparen: '(',
  rparen: ')',
  lbrack: '[',
  rbrack: ']',
  lbrace: '{',
  rbrace: '}',
  vert: '|',
  Vert: '‖',
  mid: '|',
  colon: ':',
  dots: '…',
  dotsc: '…',
  dotsb: '⋯',
  dotsm: '⋯',
  dotsi: '⋯',
  implies: '⇒',
  Longrightarrow: '⇒',
  impliedby: '⇐',
  Longleftarrow: '⇐',
  iff: '⇔',
  Longleftrightarrow: '⇔',
  longleftrightarrow: '↔',
  longrightarrow: '→',
  longleftarrow: '←',
  gets: '←',
  land: '∧',
  lor: '∨',
  lnot: '¬',
  varnothing: '∅',
  triangle: '△',
  bigtriangleup: '△',
  oplus: '⊕',
  ominus: '⊖',
  otimes: '⊗',
  oslash: '⊘',
  odot: '⊙',
  cong: '≅',
  simeq: '≃',
}

class LatexError extends Error {}

// ---- OMML -> LaTeX subset (inverse of latexToOmml) ----

class UnsupportedOmml extends Error {}

/** lazy inverse lookup tables (the forward tables are declared further down) */
function lazyMap(build: () => Map<string, string>): () => Map<string, string> {
  let map: Map<string, string> | null = null
  return () => (map ??= build())
}

/** char -> canonical \command (first name wins for aliased symbols) */
const symbolCommands = lazyMap(() => {
  const map = new Map<string, string>()
  for (const [name, ch] of Object.entries(LATEX_SYMBOLS)) {
    if (!map.has(ch)) map.set(ch, name)
  }
  return map
})

const naryCommands = lazyMap(() => {
  const map = new Map<string, string>()
  for (const [name, { chr }] of Object.entries(NARY_OPS)) {
    if (!map.has(chr)) map.set(chr, name)
  }
  return map
})

const accentCommands = lazyMap(() => {
  const map = new Map<string, string>()
  for (const [name, ch] of Object.entries(ACCENT_CHARS)) {
    if (!map.has(ch)) map.set(ch, name)
  }
  return map
})

/** delimiter char -> \left/\right token ('' = invisible '.') */
const delimTokens = lazyMap(() => {
  const map = new Map<string, string>([['', '.']])
  for (const [token, ch] of Object.entries(LEFT_RIGHT_CHARS)) {
    if (ch !== '' && !map.has(ch)) map.set(ch, token)
  }
  return map
})

/** "begChr endChr" -> matrix environment name */
const matrixEnvs = lazyMap(() => {
  const map = new Map<string, string>()
  for (const [env, delims] of Object.entries(MATRIX_DELIMS)) {
    if (env !== 'matrix' && delims) map.set(`${delims.beg} ${delims.end}`, env)
  }
  return map
})

/**
 * Decompile a single <m:oMath> fragment back into the LaTeX subset that
 * latexToOmml accepts. Returns null when the formula uses structures the
 * subset cannot express (the caller then keeps token-level editing only).
 * The result is semantically equivalent, not byte-identical: it is only used
 * when the user actually edits the formula, so regeneration is expected.
 */
export function ommlToLatex(ommlXml: string): string | null {
  const fragments = ommlFragmentsOf(ommlXml)
  const sources = fragments.length > 0 ? fragments : [ommlXml]
  if (sources.length !== 1) return null
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(sources[0]) as XNode[]
  } catch {
    return null
  }
  const root = parsed.find((n) => nameOf(n) === 'm:oMath')
  if (!root) return null
  try {
    return latexOfChildren(childrenOf(root))
      .trim()
      .replace(/\s{2,}/g, ' ')
  } catch (e) {
    if (e instanceof UnsupportedOmml) return null
    throw e
  }
}

function latexOfChildren(nodes: XNode[]): string {
  return nodes
    .filter((n) => !!nameOf(n))
    .map(latexOfNode)
    .join('')
}

/** m:e / m:num / ... container -> its content as LaTeX ('' when absent) */
function latexSlot(parent: XNode, name: string): string {
  const slot = findChild(parent, name)
  if (!slot) return ''
  return latexOfChildren(contentChildren(slot))
}

function latexOfNode(node: XNode): string {
  switch (nameOf(node)) {
    case 'm:r':
      return runToLatex(node)
    case 'm:t':
      return charsToLatex(textOf(node))
    case 'm:f': {
      const type = propVal(node, 'm:fPr', 'm:type')
      // bare noBar fractions only exist inside \binom's m:d wrapper (handled
      // there); any other styled fraction is outside the subset
      if (type !== undefined && type !== 'bar') throw new UnsupportedOmml()
      return `\\frac{${latexSlot(node, 'm:num')}}{${latexSlot(node, 'm:den')}}`
    }
    case 'm:sSup':
      return `{${latexSlot(node, 'm:e')}}^{${latexSlot(node, 'm:sup')}}`
    case 'm:sSub':
      return `{${latexSlot(node, 'm:e')}}_{${latexSlot(node, 'm:sub')}}`
    case 'm:sSubSup':
      return `{${latexSlot(node, 'm:e')}}_{${latexSlot(node, 'm:sub')}}^{${latexSlot(node, 'm:sup')}}`
    case 'm:rad':
      if (propOn(node, 'm:radPr', 'm:degHide') || !findChild(node, 'm:deg')) {
        return `\\sqrt{${latexSlot(node, 'm:e')}}`
      }
      return `\\sqrt[${latexSlot(node, 'm:deg')}]{${latexSlot(node, 'm:e')}}`
    case 'm:d':
      return delimiterToLatex(node)
    case 'm:nary': {
      const chr = propVal(node, 'm:naryPr', 'm:chr') ?? '∫'
      const command = naryCommands().get(chr)
      if (!command) throw new UnsupportedOmml()
      const sub = propOn(node, 'm:naryPr', 'm:subHide') ? '' : `_{${latexSlot(node, 'm:sub')}}`
      const sup = propOn(node, 'm:naryPr', 'm:supHide') ? '' : `^{${latexSlot(node, 'm:sup')}}`
      return `\\${command}${sub}${sup} {${latexSlot(node, 'm:e')}}`
    }
    case 'm:func': {
      const name = plainTextOfRuns(findChild(node, 'm:fName')).trim()
      const arg = `{${latexSlot(node, 'm:e')}}`
      if (LATEX_FUNCTIONS.has(name)) return `\\${name} ${arg}`
      if (name === 'lim') return `\\lim ${arg}`
      if (/^[A-Za-z]+$/.test(name)) return `\\operatorname{${name}} ${arg}`
      throw new UnsupportedOmml()
    }
    case 'm:limLow': {
      const base = plainTextOfRuns(findChild(node, 'm:e')).trim()
      if (base === 'lim') return `\\lim_{${latexSlot(node, 'm:lim')}}`
      throw new UnsupportedOmml()
    }
    case 'm:acc': {
      const chr = propVal(node, 'm:accPr', 'm:chr') ?? '̂'
      const command = accentCommands().get(chr)
      if (!command) throw new UnsupportedOmml()
      return `\\${command}{${latexSlot(node, 'm:e')}}`
    }
    case 'm:bar': {
      const pos = propVal(node, 'm:barPr', 'm:pos') ?? 'bot'
      return `\\${pos === 'top' ? 'overline' : 'underline'}{${latexSlot(node, 'm:e')}}`
    }
    case 'm:groupChr': {
      const chr = propVal(node, 'm:groupChrPr', 'm:chr') ?? '⏟'
      if (chr === '⏟') return `\\underbrace{${latexSlot(node, 'm:e')}}`
      if (chr === '⏞') return `\\overbrace{${latexSlot(node, 'm:e')}}`
      throw new UnsupportedOmml()
    }
    case 'm:m':
      return `\\begin{matrix} ${matrixBody(node)} \\end{matrix}`
    case 'm:box':
    case 'm:borderBox':
    case 'm:phant':
      return latexSlot(node, 'm:e')
    case undefined:
      return ''
    default:
      throw new UnsupportedOmml()
  }
}

/** rows of an m:m / m:eqArr as "a & b \\ c & d" */
function matrixBody(node: XNode): string {
  const rowName = findChildren(node, 'm:mr').length > 0 ? 'm:mr' : 'm:e'
  const rows = childrenOf(node)
    .filter((c) => nameOf(c) === rowName)
    .map((row) =>
      rowName === 'm:mr'
        ? childrenOf(row)
            .filter((c) => nameOf(c) === 'm:e')
            .map((cell) => latexOfChildren(contentChildren(cell)))
            .join(' & ')
        : latexOfChildren(contentChildren(row)),
    )
  return rows.join(' \\\\ ')
}

function delimiterToLatex(node: XNode): string {
  const beg = propVal(node, 'm:dPr', 'm:begChr') ?? '('
  const end = propVal(node, 'm:dPr', 'm:endChr') ?? ')'
  const slots = childrenOf(node).filter((c) => nameOf(c) === 'm:e')
  if (slots.length !== 1) throw new UnsupportedOmml()
  const inner = contentChildren(slots[0])

  // \binom: parenthesised single noBar fraction
  if (
    beg === '(' &&
    end === ')' &&
    inner.length === 1 &&
    nameOf(inner[0]) === 'm:f' &&
    propVal(inner[0], 'm:fPr', 'm:type') === 'noBar'
  ) {
    return `\\binom{${latexSlot(inner[0], 'm:num')}}{${latexSlot(inner[0], 'm:den')}}`
  }
  // matrix environments: delimiters wrapping a single matrix / equation array
  if (inner.length === 1 && (nameOf(inner[0]) === 'm:m' || nameOf(inner[0]) === 'm:eqArr')) {
    const env = matrixEnvs().get(`${beg} ${end}`)
    if (env) return `\\begin{${env}} ${matrixBody(inner[0])} \\end{${env}}`
  }
  const begTok = delimTokens().get(beg)
  const endTok = delimTokens().get(end)
  if (begTok === undefined || endTok === undefined) throw new UnsupportedOmml()
  return `\\left${begTok} ${latexOfChildren(inner)} \\right${endTok}`
}

/** concatenated m:t text of all m:r children (for function names / lim) */
function plainTextOfRuns(node: XNode | undefined): string {
  if (!node) return ''
  let out = ''
  for (const run of findChildren(node, 'm:r')) {
    for (const child of childrenOf(run)) {
      if (nameOf(child) === 'm:t') out += textOf(child)
    }
  }
  return out
}

function runToLatex(run: XNode): string {
  const sty = propVal(run, 'm:rPr', 'm:sty')
  const plain = sty === 'p' || !!findChild(findChild(run, 'm:rPr') ?? {}, 'm:nor')
  let text = ''
  for (const child of childrenOf(run)) {
    if (nameOf(child) === 'm:t') text += textOf(child)
  }
  if (!plain) return charsToLatex(text)
  if (text === '') return ''
  const trimmed = text.trim()
  if (trimmed === '') return ' '
  if (LATEX_FUNCTIONS.has(trimmed)) return `\\${trimmed} `
  if (trimmed === 'lim') return '\\lim '
  return plainRunToLatex(text)
}

/** parser-special characters that need escaping in ordinary math text */
const CHAR_ESCAPES: Record<string, string> = {
  '{': '\\{ ',
  '}': '\\} ',
  _: '\\_ ',
  '^': '\\^ ',
  '&': '\\& ',
  '%': '\\% ',
  $: '\\$ ',
  '#': '\\# ',
}

const UNICODE_SYMBOL_ALIASES: Record<string, string> = {
  '⟹': '\\Longrightarrow ',
  '⟸': '\\Longleftarrow ',
  '⟺': '\\Longleftrightarrow ',
  '⟶': '\\longrightarrow ',
  '⟵': '\\longleftarrow ',
  '⟷': '\\longleftrightarrow ',
  '·': '\\cdot ',
  '∙': '\\cdot ',
  '−': '-',
  '″': "''",
}

const ASCII_MATH_OPS = new Set('=+<>!*')

function plainRunToLatex(text: string): string {
  const chars = [...text]
  let out = ''
  let plainBuf = ''
  const flushPlain = () => {
    if (!plainBuf) return
    out += plainBuf.trim() === '' ? ' ' : `\\text{${plainBuf.replace(/~/g, '\\textasciitilde{}')}}`
    plainBuf = ''
  }
  let i = 0
  while (i < chars.length) {
    const ch = chars[i]
    if (ch === '\\' || ch === '\n') throw new UnsupportedOmml()
    const prev = i > 0 ? chars[i - 1] : ''
    const next = i + 1 < chars.length ? chars[i + 1] : ''
    if (ch in CHAR_ESCAPES) {
      flushPlain()
      out += CHAR_ESCAPES[ch]
      i++
      continue
    }
    if (ch in UNICODE_SYMBOL_ALIASES) {
      flushPlain()
      out += UNICODE_SYMBOL_ALIASES[ch]
      i++
      continue
    }
    const symCmd = symbolCommands().get(ch)
    if (symCmd) {
      flushPlain()
      out += `\\${symCmd} `
      i++
      continue
    }
    if (ch === '~') {
      flushPlain()
      out += '\\textasciitilde{}'
      i++
      continue
    }
    if (ch === '-' || ch === '/') {
      if (isWordInternalSep(chars, i)) {
        plainBuf += ch
      } else {
        flushPlain()
        out += ch
      }
      i++
      continue
    }
    if ((ch === ',' || ch === '.') && plainBuf === '' && /[0-9]/.test(prev) && /[0-9]/.test(next)) {
      out += ch === ',' ? '{,}' : '.'
      i++
      continue
    }
    if (ASCII_MATH_OPS.has(ch)) {
      flushPlain()
      out += ch
      i++
      continue
    }
    if (/[0-9]/.test(ch) && plainBuf.trim() === '') {
      flushPlain()
      let num = ''
      while (i < chars.length && /[0-9]/.test(chars[i])) num += chars[i++]
      out += num
      continue
    }
    plainBuf += ch
    i++
  }
  flushPlain()
  return out
}

function charsToLatex(text: string): string {
  const chars = [...text]
  let out = ''
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i]
    if (ch === '\\' || ch === '\n') throw new UnsupportedOmml()
    if (
      ch === ',' &&
      i > 0 &&
      i + 1 < chars.length &&
      /[0-9]/.test(chars[i - 1]) &&
      /[0-9]/.test(chars[i + 1])
    ) {
      out += '{,}'
      continue
    }
    if (ch in CHAR_ESCAPES) {
      out += CHAR_ESCAPES[ch]
      continue
    }
    if (ch in UNICODE_SYMBOL_ALIASES) {
      out += UNICODE_SYMBOL_ALIASES[ch]
      continue
    }
    const command = symbolCommands().get(ch)
    out += command ? `\\${command} ` : ch
  }
  return out
}

interface LatexParser {
  src: string
  pos: number
  options?: LatexToOmmlOptions
}

export interface LatexToOmmlOptions {
  /** Base math size in half-points (matches Word's w:sz on <m:r>) */
  sizeHalfPoints?: number
  /** OpenType math font name (e.g. "Cambria Math") written to <w:rFonts> */
  mathFont?: string
}

/**
 * Convert a practical LaTeX subset into OMML (the children of <m:oMath>).
 * Supported: \frac \binom \sqrt[n] ^ _ \sum/\int/... with limits,
 * \left(\right), matrix environments, accents, greek letters and common
 * symbols, \text{}, function names. Throws Error (with a Chinese message)
 * on syntax the subset does not cover.
 */
export function latexToOmml(latex: string, options?: LatexToOmmlOptions): string {
  const parser: LatexParser = { src: latex, pos: 0, options }
  const out = parseSequence(parser, () => parser.pos >= parser.src.length)
  if (parser.pos < parser.src.length) {
    throw new LatexError(`Cannot parse: "${parser.src.slice(parser.pos, parser.pos + 12)}"`)
  }
  return out
}

function buildMathWordRPr(options?: LatexToOmmlOptions): string {
  const font = options?.mathFont?.trim()
  const sz =
    options?.sizeHalfPoints && Number.isFinite(options.sizeHalfPoints) && options.sizeHalfPoints > 0
      ? Math.round(options.sizeHalfPoints)
      : undefined
  if (!font && !sz) return ''
  const fontXml = font
    ? `<w:rFonts w:ascii="${escapeXmlAttr(font)}" w:hAnsi="${escapeXmlAttr(font)}"/>`
    : ''
  const szXml = sz ? `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>` : ''
  return `<w:rPr>${fontXml}${szXml}</w:rPr>`
}

/** OMML for a display formula paragraph created by the editor */
export function mathParagraphXml(
  omml: string,
  align: 'left' | 'center' | 'right' = 'center',
  options?: LatexToOmmlOptions,
): string {
  const jc = align === 'center' ? '' : `<w:jc w:val="${align}"/>`
  const rPr = buildMathWordRPr(options)
  const pPr = jc || rPr ? `<w:pPr>${jc}${rPr}</w:pPr>` : ''
  return (
    `<w:p>${pPr}<m:oMathPara><m:oMathParaPr><m:jc m:val="${align === 'center' ? 'center' : align}"/></m:oMathParaPr>` +
    `<m:oMath>${omml}</m:oMath></m:oMathPara></w:p>`
  )
}

function mathRun(text: string, plain = false, options?: LatexToOmmlOptions): string {
  if (text === '') return ''
  const rPr = plain ? '<m:rPr><m:sty m:val="p"/></m:rPr>' : ''
  const wordRPr = buildMathWordRPr(options)
  return `<m:r>${rPr}${wordRPr}<m:t xml:space="preserve">${escapeXmlText(text)}</m:t></m:r>`
}

function peek(p: LatexParser): string {
  return p.src[p.pos] ?? ''
}

function skipSpaces(p: LatexParser): void {
  while (/\s/.test(peek(p))) p.pos++
}

/** \name control sequence at cursor (cursor just after the backslash) */
function readControlName(p: LatexParser): string {
  const m = /^[A-Za-z]+/.exec(p.src.slice(p.pos))
  if (m) {
    p.pos += m[0].length
    return m[0]
  }
  const ch = p.src[p.pos] ?? ''
  p.pos++
  return ch
}

/** required {...} group, or — LaTeX semantics — exactly one token, as OMML */
function parseGroup(p: LatexParser): string {
  skipSpaces(p)
  if (peek(p) === '{') {
    p.pos++
    const out = parseSequence(p, () => peek(p) === '}')
    if (peek(p) !== '}') throw new LatexError('Missing matching }')
    p.pos++
    return out
  }
  if (peek(p) === '\\') {
    p.pos++
    return parseControl(p)
  }
  const ch = peek(p)
  if (ch === '' || '{}^_&'.includes(ch)) throw new LatexError('An argument is required here')
  p.pos++
  return mathRun(ch, false, p.options)
}

/** raw text of a {...} group (for \text / \begin names) */
function readBraceText(p: LatexParser): string {
  skipSpaces(p)
  if (peek(p) !== '{') throw new LatexError('Expected { here')
  p.pos++
  let depth = 1
  let out = ''
  while (p.pos < p.src.length) {
    const ch = p.src[p.pos++]
    if (ch === '\\' && p.pos < p.src.length) {
      out += ch + p.src[p.pos++]
      continue
    }
    if (ch === '{') depth++
    else if (ch === '}') {
      depth--
      if (depth === 0) return out
    }
    if (depth > 0) out += ch
  }
  throw new LatexError('Missing matching }')
}

/** Unescape LaTeX text-mode escapes into plain OMML characters */
function unescapeLatexText(s: string): string {
  return s
    .replace(/\\textbackslash(?![A-Za-z])\s*/g, '\\')
    .replace(/\\textasciicircum(?![A-Za-z])\s*/g, '^')
    .replace(/\\textasciitilde(?![A-Za-z])\s*/g, '~')
    .replace(/\\([%&$#_{} ~^])/g, '$1')
}

/** sequence until `stop` says done; applies ^/_ scripts to the previous atom */
function parseSequence(p: LatexParser, stop: () => boolean): string {
  const atoms: string[] = []
  for (;;) {
    skipSpaces(p)
    if (p.pos >= p.src.length || stop()) break
    const ch = peek(p)
    if (ch === '^' || ch === '_') {
      p.pos++
      const script = parseGroup(p)
      skipSpaces(p)
      const other = peek(p)
      const base = atoms.pop() ?? mathRun('', false, p.options)
      if ((other === '^' || other === '_') && other !== ch) {
        p.pos++
        const second = parseGroup(p)
        const sub = ch === '_' ? script : second
        const sup = ch === '^' ? script : second
        atoms.push(
          `<m:sSubSup><m:e>${base}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`,
        )
      } else if (ch === '^') {
        atoms.push(`<m:sSup><m:e>${base}</m:e><m:sup>${script}</m:sup></m:sSup>`)
      } else {
        atoms.push(`<m:sSub><m:e>${base}</m:e><m:sub>${script}</m:sub></m:sSub>`)
      }
      continue
    }
    atoms.push(parseAtom(p))
  }
  return atoms.join('')
}

/** one atom: control sequence, group, or a run of ordinary characters */
function parseAtom(p: LatexParser): string {
  skipSpaces(p)
  const ch = peek(p)
  if (ch === '') return ''
  if (ch === '{') return parseGroup(p)
  if (ch === '}') throw new LatexError('Unexpected }')
  if (ch === '\\') {
    p.pos++
    return parseControl(p)
  }
  // ordinary characters up to the next special char (kept as one m:r)
  let text = ''
  while (p.pos < p.src.length && !'\\{}^_&'.includes(peek(p)) && peek(p) !== '\n') {
    text += p.src[p.pos++]
  }
  if (text === '') throw new LatexError(`Cannot parse: "${ch}"`)
  // a following script binds to the last character only ("ab^2" = a·b²):
  // rewind so it becomes its own atom on the next pass
  const chars = [...text]
  if ((peek(p) === '^' || peek(p) === '_') && chars.length > 1) {
    p.pos -= chars[chars.length - 1].length
    return mathRun(chars.slice(0, -1).join(''), false, p.options)
  }
  return mathRun(text, false, p.options)
}

function skipLimitsModifier(p: LatexParser): void {
  skipSpaces(p)
  const m = /^\\(limits|nolimits)(?![A-Za-z])/.exec(p.src.slice(p.pos))
  if (m) {
    p.pos += m[0].length
    skipSpaces(p)
  }
}

function naryOmml(p: LatexParser, chr: string, limLoc: 'undOvr' | 'subSup'): string {
  let sub = ''
  let sup = ''
  for (let k = 0; k < 2; k++) {
    skipLimitsModifier(p)
    const ch = peek(p)
    if (ch === '_' && sub === '') {
      p.pos++
      sub = parseGroup(p)
    } else if (ch === '^' && sup === '') {
      p.pos++
      sup = parseGroup(p)
    } else break
  }
  // operand: the next {...} group when present, else the nary stands alone
  skipSpaces(p)
  const operand = peek(p) === '{' ? parseGroup(p) : ''
  const pr =
    `<m:naryPr><m:chr m:val="${escapeXmlAttr(chr)}"/><m:limLoc m:val="${limLoc}"/>` +
    (sub === '' ? '<m:subHide m:val="1"/>' : '') +
    (sup === '' ? '<m:supHide m:val="1"/>' : '') +
    '</m:naryPr>'
  return (
    `<m:nary>${pr}` +
    (sub === '' ? '' : `<m:sub>${sub}</m:sub>`) +
    (sup === '' ? '' : `<m:sup>${sup}</m:sup>`) +
    `<m:e>${operand}</m:e></m:nary>`
  )
}

function matrixOmml(p: LatexParser, env: string): string {
  const delims = MATRIX_DELIMS[env]
  if (env === 'array') {
    skipSpaces(p)
    if (peek(p) === '[') {
      const close = p.src.indexOf(']', p.pos)
      if (close !== -1) p.pos = close + 1
    }
    skipSpaces(p)
    if (peek(p) === '{') readBraceText(p)
  }
  const rows: string[][] = [[]]
  let done = false
  while (!done) {
    const cell = parseSequence(p, () => {
      if (peek(p) === '&') return true
      if (p.src.startsWith('\\\\', p.pos)) return true
      if (p.src.startsWith('\\end', p.pos)) return true
      return false
    })
    rows[rows.length - 1].push(cell)
    if (peek(p) === '&') {
      p.pos++
    } else if (p.src.startsWith('\\\\', p.pos)) {
      p.pos += 2
      rows.push([])
    } else if (p.src.startsWith('\\end', p.pos)) {
      p.pos += 4
      const closing = readBraceText(p)
      if (closing !== env) throw new LatexError(`\\end{${closing}} does not match \\begin{${env}}`)
      done = true
    } else {
      throw new LatexError(`\\begin{${env}} is missing \\end{${env}}`)
    }
  }
  const body = rows
    .filter((row) => row.length > 1 || row[0] !== '')
    .map((row) => `<m:mr>${row.map((cell) => `<m:e>${cell}</m:e>`).join('')}</m:mr>`)
    .join('')
  const matrix = `<m:m>${body}</m:m>`
  if (!delims) return matrix
  return (
    '<m:d><m:dPr>' +
    `<m:begChr m:val="${escapeXmlAttr(delims.beg)}"/>` +
    `<m:endChr m:val="${escapeXmlAttr(delims.end)}"/>` +
    `</m:dPr><m:e>${matrix}</m:e></m:d>`
  )
}

const LEFT_RIGHT_CHARS: Record<string, string> = {
  '(': '(',
  ')': ')',
  '[': '[',
  ']': ']',
  '|': '|',
  '.': '',
  '\\{': '{',
  '\\}': '}',
  '\\|': '‖',
  '\\lparen': '(',
  '\\rparen': ')',
  '\\lbrack': '[',
  '\\rbrack': ']',
  '\\lbrace': '{',
  '\\rbrace': '}',
  '\\vert': '|',
  '\\Vert': '‖',
  '\\mid': '|',
  '\\langle': '⟨',
  '\\rangle': '⟩',
  '\\lfloor': '⌊',
  '\\rfloor': '⌋',
  '\\lceil': '⌈',
  '\\rceil': '⌉',
}

function readDelimiter(p: LatexParser): string {
  skipSpaces(p)
  if (peek(p) === '\\') {
    const start = p.pos
    p.pos++
    const name = readControlName(p)
    const key = '\\' + name
    if (key in LEFT_RIGHT_CHARS) return LEFT_RIGHT_CHARS[key]
    p.pos = start
    throw new LatexError(`Unsupported delimiter: \\${name}`)
  }
  const ch = peek(p)
  if (ch in LEFT_RIGHT_CHARS) {
    p.pos++
    return LEFT_RIGHT_CHARS[ch]
  }
  throw new LatexError(`Unsupported delimiter: "${ch}"`)
}

function parseControl(p: LatexParser): string {
  const emit = (text: string, plain = false) => mathRun(text, plain, p.options)
  const name = readControlName(p)
  if (name in LATEX_SYMBOLS) return emit(LATEX_SYMBOLS[name])
  if (name in EXTRA_LATEX_SYMBOLS) return emit(EXTRA_LATEX_SYMBOLS[name])
  if (name in NARY_OPS) return naryOmml(p, NARY_OPS[name].chr, NARY_OPS[name].limLoc)
  if (name in ACCENT_CHARS) {
    const base = parseGroup(p)
    return `<m:acc><m:accPr><m:chr m:val="${escapeXmlAttr(ACCENT_CHARS[name])}"/></m:accPr><m:e>${base}</m:e></m:acc>`
  }
  if (LATEX_FUNCTIONS.has(name)) return emit(name, true)
  switch (name) {
    case 'frac':
    case 'dfrac':
    case 'tfrac':
    case 'cfrac': {
      const num = parseGroup(p)
      const den = parseGroup(p)
      return `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`
    }
    case 'binom':
    case 'dbinom':
    case 'tbinom': {
      const top = parseGroup(p)
      const bottom = parseGroup(p)
      return (
        '<m:d><m:e><m:f><m:fPr><m:type m:val="noBar"/></m:fPr>' +
        `<m:num>${top}</m:num><m:den>${bottom}</m:den></m:f></m:e></m:d>`
      )
    }
    case 'sqrt': {
      skipSpaces(p)
      let deg = ''
      if (peek(p) === '[') {
        // ordinary-char runs do not stop at ']', so isolate the degree source
        // up to the closing bracket and parse it as its own sequence
        p.pos++
        const close = p.src.indexOf(']', p.pos)
        if (close === -1) throw new LatexError('Missing matching ]')
        const sub: LatexParser = { src: p.src.slice(p.pos, close), pos: 0, options: p.options }
        deg = parseSequence(sub, () => sub.pos >= sub.src.length)
        p.pos = close + 1
      }
      const inner = parseGroup(p)
      if (deg === '') {
        return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${inner}</m:e></m:rad>`
      }
      return `<m:rad><m:deg>${deg}</m:deg><m:e>${inner}</m:e></m:rad>`
    }
    case 'overline':
      return `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${parseGroup(p)}</m:e></m:bar>`
    case 'underline':
      return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${parseGroup(p)}</m:e></m:bar>`
    case 'boxed':
      return `<m:borderBox><m:e>${parseGroup(p)}</m:e></m:borderBox>`
    case 'underbrace':
      return (
        '<m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr>' +
        `<m:e>${parseGroup(p)}</m:e></m:groupChr>`
      )
    case 'overbrace':
      return (
        '<m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/></m:groupChrPr>' +
        `<m:e>${parseGroup(p)}</m:e></m:groupChr>`
      )
    case 'text':
    case 'textbf':
    case 'textit':
    case 'textrm':
    case 'textsf':
    case 'texttt':
    case 'mbox':
    case 'hbox':
    case 'mathrm':
      return emit(unescapeLatexText(readBraceText(p)), true)
    case 'operatorname':
      return emit(readBraceText(p), true)
    case 'mathbf':
    case 'mathit':
    case 'mathsf':
    case 'mathtt':
    case 'mathcal':
    case 'mathbb':
    case 'mathfrak':
    case 'mathscr':
    case 'boldsymbol':
    case 'bm':
      return parseGroup(p)
    case 'differentialD':
      return emit('d', true)
    case 'CapitalDifferentialD':
      return emit('D', true)
    case 'placeholder': {
      skipSpaces(p)
      if (peek(p) === '[') {
        const close = p.src.indexOf(']', p.pos)
        if (close !== -1) p.pos = close + 1
      }
      skipSpaces(p)
      if (peek(p) === '{') {
        const inner = parseGroup(p)
        return inner || emit('□')
      }
      return emit('□')
    }
    case 'underset': {
      const lim = parseGroup(p)
      const base = parseGroup(p)
      return `<m:limLow><m:e>${base}</m:e><m:lim>${lim}</m:lim></m:limLow>`
    }
    case 'overset': {
      const lim = parseGroup(p)
      const base = parseGroup(p)
      return `<m:limUpp><m:e>${base}</m:e><m:lim>${lim}</m:lim></m:limUpp>`
    }
    case 'lim': {
      skipLimitsModifier(p)
      if (peek(p) === '_') {
        p.pos++
        const lim = parseGroup(p)
        return `<m:limLow><m:e>${emit('lim', true)}</m:e><m:lim>${lim}</m:lim></m:limLow>`
      }
      return emit('lim', true)
    }
    case 'left':
    case 'mleft': {
      const beg = readDelimiter(p)
      const body = parseSequence(
        p,
        () => p.src.startsWith('\\right', p.pos) || p.src.startsWith('\\mright', p.pos),
      )
      if (p.src.startsWith('\\mright', p.pos)) {
        p.pos += '\\mright'.length
      } else if (p.src.startsWith('\\right', p.pos)) {
        p.pos += '\\right'.length
      } else {
        throw new LatexError('\\left is missing a matching \\right')
      }
      const end = readDelimiter(p)
      return (
        '<m:d><m:dPr>' +
        `<m:begChr m:val="${escapeXmlAttr(beg)}"/><m:endChr m:val="${escapeXmlAttr(end)}"/>` +
        `</m:dPr><m:e>${body}</m:e></m:d>`
      )
    }
    case 'begin': {
      const env = readBraceText(p)
      if (!(env in MATRIX_DELIMS)) throw new LatexError(`Unsupported environment: \\begin{${env}}`)
      return matrixOmml(p, env)
    }
    case 'displaystyle':
    case 'textstyle':
    case 'scriptstyle':
    case 'scriptscriptstyle':
    case 'limits':
    case 'nolimits':
      return ''
    case 'square':
    case 'Box':
      return emit('□')
    case ',':
    case ';':
    case ':':
    case '>':
    case ' ':
    case 'quad':
    case 'qquad':
      return emit(' ')
    case '!':
      return ''
    case '\\':
      throw new LatexError('\\\\ is only allowed inside matrix environments')
    case '{':
      return emit('{')
    case '}':
      return emit('}')
    case '%':
    case '&':
    case '$':
    case '#':
    case '_':
    case '^':
      return emit(name)
    default:
      throw new LatexError(`Unsupported command: \\${name}`)
  }
}
