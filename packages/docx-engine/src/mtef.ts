import * as CFB from 'cfb'

/**
 * MTEF (MathType Equation Format / Microsoft Equation 3.0) parser.
 *
 * Decodes legacy embedded OLE equation objects (word/embeddings/oleObject*.bin)
 * into standard LaTeX strings, enabling full rendering with KaTeX and
 * round-trip serialization to Word-standard <m:oMath>.
 */

export const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const

/**
 * Extract the raw MTEF byte stream from an OLE storage container or raw buffer.
 * Supports:
 * 1. OLE2 / CFB compound files containing the "Equation Native" stream.
 * 2. OLE 1.0 container files with an embedded EQNOLEFILEHDR.
 * 3. Raw MTEF byte streams (starting with 0x1C header or version byte 0x03/0x05).
 */
export function extractMtefFromOle(binBytes: Uint8Array): Uint8Array | null {
  if (!binBytes || binBytes.length === 0) return null

  // 1. Check if this is an OLE2 Compound File Binary (CFBF)
  const isCfb =
    binBytes.length >= OLE2_MAGIC.length &&
    OLE2_MAGIC.every((val, idx) => binBytes[idx] === val)

  if (isCfb) {
    try {
      const container = CFB.read(binBytes, { type: 'buffer' })
      const paths = container.FullPaths ?? []
      let eqStream: Uint8Array | null = null

      for (let i = 0; i < paths.length; i++) {
        const entry = container.FileIndex[i]
        if (!entry || entry.type !== 2) continue
        const rawName = entry.name || ''
        const normName = (rawName.startsWith('\u0005') ? rawName.slice(1) : rawName).toLowerCase()
        if (
          normName === 'equation native' ||
          normName.includes('equation') ||
          normName.includes('mathtype')
        ) {
          eqStream = toUint8Array(entry.content)
          break
        }
      }

      if (eqStream && eqStream.length > 0) {
        return stripEqnOleHeader(eqStream)
      }
    } catch {
      // Fall through to raw stream scan if CFB reader encounters unexpected structure
    }
  }

  // 2. Direct EQNOLEFILEHDR check (starts with 0x001C length)
  const stripped = stripEqnOleHeader(binBytes)
  if (stripped) return stripped

  // 3. Scan for MTEF header signature in the buffer
  return scanForMtef(binBytes)
}

function toUint8Array(content: unknown): Uint8Array {
  if (content instanceof Uint8Array) return content
  if (Array.isArray(content)) return Uint8Array.from(content as number[])
  if (typeof content === 'string') return new TextEncoder().encode(content)
  return new Uint8Array(0)
}

/**
 * If the stream begins with a 28-byte EQNOLEFILEHDR (cbHdr = 0x001C),
 * strip the 28 bytes and return the MTEF payload.
 */
function stripEqnOleHeader(bytes: Uint8Array): Uint8Array | null {
  if (bytes.length >= 28 && bytes[0] === 0x1c && bytes[1] === 0x00) {
    const ver = bytes[28]
    if (ver === 3 || ver === 5 || ver === 2 || ver === 4) {
      return bytes.subarray(28)
    }
  }
  if (bytes.length >= 5) {
    const ver = bytes[0]
    if (
      (ver === 3 || ver === 5 || ver === 2 || ver === 4) &&
      (bytes[1] === 0 || bytes[1] === 1) &&
      (bytes[2] === 0 || bytes[2] === 1)
    ) {
      return bytes
    }
  }
  return null
}

/**
 * Scan for MTEF signature (version byte 0x03 or 0x05, platform 0x00/0x01, product 0x00/0x01)
 */
function scanForMtef(bytes: Uint8Array): Uint8Array | null {
  // First check if an EQNOLEFILEHDR is offset somewhere in the stream
  for (let i = 0; i <= bytes.length - 28 - 5; i++) {
    if (bytes[i] === 0x1c && bytes[i + 1] === 0x00) {
      const ver = bytes[i + 28]
      if (
        (ver === 3 || ver === 5 || ver === 2 || ver === 4) &&
        (bytes[i + 29] === 0 || bytes[i + 29] === 1) &&
        (bytes[i + 30] === 0 || bytes[i + 30] === 1)
      ) {
        return bytes.subarray(i + 28)
      }
    }
  }

  // Scan directly for MTEF 5-byte header
  for (let i = 0; i <= bytes.length - 5; i++) {
    const ver = bytes[i]
    if (
      (ver === 3 || ver === 5) &&
      (bytes[i + 1] === 0 || bytes[i + 1] === 1) &&
      (bytes[i + 2] === 0 || bytes[i + 2] === 1)
    ) {
      return bytes.subarray(i)
    }
  }

  return null
}

// ---------------------------------------------------------------------------
// Symbol and Greek Character Tables
// ---------------------------------------------------------------------------

const GREEK_LOWER: Record<number, string> = {
  0x61: '\\alpha',
  0x62: '\\beta',
  0x63: '\\chi',
  0x64: '\\delta',
  0x65: '\\epsilon',
  0x66: '\\phi',
  0x67: '\\gamma',
  0x68: '\\eta',
  0x69: '\\iota',
  0x6a: '\\varphi',
  0x6b: '\\kappa',
  0x6c: '\\lambda',
  0x6d: '\\mu',
  0x6e: '\\nu',
  0x6f: 'o',
  0x70: '\\pi',
  0x71: '\\theta',
  0x72: '\\rho',
  0x73: '\\sigma',
  0x74: '\\tau',
  0x75: '\\upsilon',
  0x76: '\\varpi',
  0x77: '\\omega',
  0x78: '\\xi',
  0x79: '\\psi',
  0x7a: '\\zeta',
}

const GREEK_UPPER: Record<number, string> = {
  0x41: 'A',
  0x42: 'B',
  0x43: '\\chi',
  0x44: '\\Delta',
  0x45: 'E',
  0x46: '\\Phi',
  0x47: '\\Gamma',
  0x48: 'H',
  0x49: 'I',
  0x4a: '\\vartheta',
  0x4b: 'K',
  0x4c: '\\Lambda',
  0x4d: 'M',
  0x4e: 'N',
  0x4f: 'O',
  0x50: '\\Pi',
  0x51: '\\Theta',
  0x52: 'P',
  0x53: '\\Sigma',
  0x54: 'T',
  0x55: '\\Upsilon',
  0x56: '\\varpi',
  0x57: '\\Omega',
  0x58: '\\Xi',
  0x59: '\\Psi',
  0x5a: 'Z',
}

const SYMBOL_MAP: Record<number, string> = {
  0x2b: '+',
  0x2d: '-',
  0x3d: '=',
  0x3c: '<',
  0x3e: '>',
  0x2f: '/',
  0x2a: '*',
  0x28: '(',
  0x29: ')',
  0x5b: '[',
  0x5d: ']',
  0x7b: '\\{',
  0x7d: '\\}',
  0x7c: '|',
  0x21: '!',
  0x2c: ',',
  0x2e: '.',
  0x3a: ':',
  0x3b: ';',
  0x3f: '?',
  0xa3: '\\le',
  0xb3: '\\ge',
  0xb1: '\\pm',
  0xb9: '\\ne',
  0xb4: '\\times',
  0xb8: '\\div',
  0xb7: '\\cdot',
  0xa5: '\\infty',
  0xb6: '\\partial',
  0xd1: '\\nabla',
  0xc6: '\\emptyset',
  0xce: '\\in',
  0xcf: '\\notin',
  0xcc: '\\subset',
  0xcd: '\\supset',
  0xc9: '\\cup',
  0xc7: '\\cap',
  0xac: '\\leftarrow',
  0xae: '\\rightarrow',
  0xad: '\\uparrow',
  0xaf: '\\downarrow',
  0xd0: '\\Leftarrow',
  0xd2: '\\Rightarrow',
  0xdb: '\\Leftrightarrow',
  0xd8: '\\forall',
  0x24: '\\exists',
  0xb5: '\\propto',
  0xab: '\\approx',
  0xba: '\\equiv',
  0x7e: '\\sim',
  0xd9: '\\wedge',
  0xda: '\\vee',
  0xdc: '\\neg',
  0xb0: '^{\\circ}',
  0xbc: '\\ldots',
}

const UNICODE_MAP: Record<number, string> = {
  0x03b1: '\\alpha',
  0x03b2: '\\beta',
  0x03b3: '\\gamma',
  0x03b4: '\\delta',
  0x03b5: '\\epsilon',
  0x03b6: '\\zeta',
  0x03b7: '\\eta',
  0x03b8: '\\theta',
  0x03b9: '\\iota',
  0x03ba: '\\kappa',
  0x03bb: '\\lambda',
  0x03bc: '\\mu',
  0x03bd: '\\nu',
  0x03be: '\\xi',
  0x03c0: '\\pi',
  0x03c1: '\\rho',
  0x03c2: '\\varsigma',
  0x03c3: '\\sigma',
  0x03c4: '\\tau',
  0x03c5: '\\upsilon',
  0x03c6: '\\phi',
  0x03c7: '\\chi',
  0x03c8: '\\psi',
  0x03c9: '\\omega',
  0x0393: '\\Gamma',
  0x0394: '\\Delta',
  0x0398: '\\Theta',
  0x039b: '\\Lambda',
  0x039e: '\\Xi',
  0x03a0: '\\Pi',
  0x03a3: '\\Sigma',
  0x03a5: '\\Upsilon',
  0x03a6: '\\Phi',
  0x03a8: '\\Psi',
  0x03a9: '\\Omega',
  0x2212: '-',
  0x2264: '\\le',
  0x2265: '\\ge',
  0x2260: '\\ne',
  0x00b1: '\\pm',
  0x00d7: '\\times',
  0x00f7: '\\div',
  0x22c5: '\\cdot',
  0x221e: '\\infty',
  0x2202: '\\partial',
  0x2207: '\\nabla',
  0x2208: '\\in',
  0x2209: '\\notin',
  0x2282: '\\subset',
  0x2283: '\\supset',
  0x222a: '\\cup',
  0x2229: '\\cap',
  0x221a: '\\sqrt',
  0x2248: '\\approx',
  0x2261: '\\equiv',
  0x2192: '\\rightarrow',
  0x2190: '\\leftarrow',
  0x21d2: '\\Rightarrow',
  0x21d0: '\\Leftarrow',
  0x21d4: '\\Leftrightarrow',
  0x2200: '\\forall',
  0x2203: '\\exists',
  0x2211: '\\sum',
  0x220f: '\\prod',
  0x222b: '\\int',
  0x2026: '\\ldots',
  0x22ef: '\\cdots',
  0x22ee: '\\vdots',
  0x22f1: '\\ddots',
}

// ---------------------------------------------------------------------------
// MTEF Record Tags and Selectors
// ---------------------------------------------------------------------------

export const MTEF_TAG = {
  END: 0,
  LINE: 1,
  CHAR: 2,
  TMPL: 3,
  PILE: 4,
  MATRIX: 5,
  EMBELL: 6,
  RULER: 7,
  FONT_STYLE_DEF: 8,
  SIZE: 9,
  FULL: 10,
  SUB: 11,
  SUB2: 12,
  SYM: 13,
  SUBSYM: 14,
  COLOR: 15,
  COLOR_DEF: 16,
  FONT_DEF: 17,
  EQN_PREFS: 18,
  ENCODING_DEF: 19,
} as const

export const MTEF_TMPL = {
  ANGLE: 0,
  PAREN: 1,
  BRACE: 2,
  BRACK: 3,
  BAR: 4,
  DBAR: 5,
  FLOOR: 6,
  CEILING: 7,
  LBLB: 8,
  RBRB: 9,
  RBLB: 10,
  LBRP: 11,
  LPRB: 12,
  ROOT: 13,
  FRACT: 14,
  SCRIPT: 15,
  UBAR: 16,
  OBAR: 17,
  LARROW: 18,
  RARROW: 19,
  BARROW: 20,
  SINT: 21,
  DINT: 22,
  TINT: 23,
  SSINT: 24,
  DSINT: 25,
  TSINT: 26,
  UHBRACE: 27,
  LHBRACE: 28,
  SUM: 29,
  PROD: 30,
  COPROD: 31,
  UNION: 32,
  INTER: 33,
  INTOP: 34,
} as const

export const MTEF_VARIATION = {
  tvSUB: 0,
  tvSUPER: 1,
  tvSUBSUP: 16,
  tvROOT_SQ: 0,
  tvROOT_NTH: 1,
  tvBAR_LEFT: 1,
  tvBAR_RIGHT: 2,
  tvFENCE_LEFT: 1,
  tvFENCE_RIGHT: 2,
} as const

export const MTEF_EMBELL = {
  DOT: 2,
  DDOT: 3,
  TDOT: 4,
  PRIME: 5,
  DPRIME: 6,
  BPRIME: 7,
  TILDE: 8,
  HAT: 9,
  NOT: 10,
  RARROW: 11,
  LARROW: 12,
  BARROW: 13,
  MBAR: 16,
  OBAR: 17,
  TPRIME: 18,
} as const

// ---------------------------------------------------------------------------
// MTEF Parser Class
// ---------------------------------------------------------------------------

class MtefParser {
  private pos = 0
  private version = 3
  private readonly bytes: Uint8Array

  constructor(bytes: Uint8Array) {
    this.bytes = bytes
  }

  parse(): string {
    if (this.bytes.length < 5) return ''

    this.version = this.bytes[0]
    this.pos = 5

    // In MTEF v5+, header includes application key (null-terminated string) and options byte
    if (this.version >= 5) {
      while (this.pos < this.bytes.length && this.bytes[this.pos] !== 0) {
        this.pos++
      }
      if (this.pos < this.bytes.length) this.pos++ // skip null terminator
      if (this.pos < this.bytes.length) this.pos++ // skip equation options byte
    }

    try {
      return this.parseEquation()
    } catch {
      return ''
    }
  }

  private parseEquation(): string {
    const parts: string[] = []
    while (this.pos < this.bytes.length) {
      const token = this.readRecord(0)
      if (token === null) break
      if (token) parts.push(token)
    }
    return cleanLatex(parts.join(''))
  }

  private readRecord(depth: number): string | null {
    if (this.pos >= this.bytes.length || depth > 60) return null

    if (this.version >= 5) {
      return this.readRecordV5(depth)
    }

    const tagByte = this.bytes[this.pos++]
    const recordType = tagByte & 0x0f
    const options = tagByte >> 4

    if (recordType === MTEF_TAG.END) {
      return null
    }

    // Skip nudge if present (0x08 flag)
    if (options & 0x08) {
      this.skipNudge()
    }

    switch (recordType) {
      case MTEF_TAG.LINE:
        return this.readLine(options, depth)
      case MTEF_TAG.CHAR:
        return this.readChar(options)
      case MTEF_TAG.TMPL:
        return this.readTemplate(options, depth)
      case MTEF_TAG.PILE:
        return this.readPile(options, depth)
      case MTEF_TAG.MATRIX:
        return this.readMatrix(options, depth)
      case MTEF_TAG.EMBELL:
        return this.readEmbell()
      case MTEF_TAG.FONT_STYLE_DEF:
        this.skipFontStyleDef()
        return ''
      case MTEF_TAG.SIZE:
        this.skipSize()
        return ''
      case MTEF_TAG.FONT_DEF:
        this.skipFontDef()
        return ''
      case MTEF_TAG.COLOR_DEF:
      case MTEF_TAG.COLOR:
        this.skipColor()
        return ''
      case MTEF_TAG.RULER:
        this.skipRuler()
        return ''
      default:
        return ''
    }
  }

  private readRecordV5(depth: number): string | null {
    if (this.pos >= this.bytes.length || depth > 60) return null
    const tag = this.bytes[this.pos++]
    if (tag === MTEF_TAG.END) return null

    switch (tag) {
      case MTEF_TAG.LINE: {
        const options = this.bytes[this.pos++] ?? 0
        if (options & 0x08) this.skipNudge()
        if (options & 0x04) this.pos += 2
        if (options & 0x02) this.skipRuler()
        if (options & 0x01) return ''
        const items: string[] = []
        while (this.pos < this.bytes.length) {
          const item = this.readRecordV5(depth + 1)
          if (item === null) break
          if (item) items.push(item)
        }
        return joinTokens(items)
      }

      case MTEF_TAG.CHAR: {
        const options = this.bytes[this.pos++] ?? 0
        if (options & 0x08) this.skipNudge()
        const rawTf = this.bytes[this.pos++] ?? 0
        const typeface = rawTf > 127 ? rawTf - 256 : rawTf
        let mtcode = 0
        if (!(options & 0x20)) {
          mtcode = (this.bytes[this.pos] ?? 0) | ((this.bytes[this.pos + 1] ?? 0) << 8)
          this.pos += 2
        }
        if (options & 0x04) this.pos += 1
        if (options & 0x10) this.pos += 2
        const embellishments: number[] = []
        if (options & 0x01) {
          while (this.pos < this.bytes.length) {
            const embTag = this.bytes[this.pos++]
            if (embTag === MTEF_TAG.END) break
            if (embTag === MTEF_TAG.EMBELL) {
              const embOpt = this.bytes[this.pos++] ?? 0
              if (embOpt & 0x08) this.skipNudge()
              embellishments.push(this.bytes[this.pos++] ?? 0)
            }
          }
        }
        let out = this.mapCharacter(mtcode, typeface)
        for (const emb of embellishments) {
          out = applyEmbellishment(out, emb)
        }
        return out
      }

      case MTEF_TAG.TMPL:
        return this.readTemplateV5(depth)

      case MTEF_TAG.PILE: {
        const options = this.bytes[this.pos++] ?? 0
        if (options & 0x08) this.skipNudge()
        this.pos += 2 // halign, valign
        if (options & 0x02) this.skipRuler()
        const lines: string[] = []
        while (this.pos < this.bytes.length) {
          const line = this.readRecordV5(depth + 1)
          if (line === null) break
          if (line) lines.push(line)
        }
        return lines.length <= 1 ? lines.join('') : `\\begin{aligned}${lines.join(' \\\\ ')}\\end{aligned}`
      }

      case MTEF_TAG.MATRIX: {
        const options = this.bytes[this.pos++] ?? 0
        if (options & 0x08) this.skipNudge()
        this.pos += 3 // valign, h_just, v_just
        const rows = this.bytes[this.pos++] || 1
        const cols = this.bytes[this.pos++] || 1
        this.pos += Math.ceil((rows + 1) / 4)
        this.pos += Math.ceil((cols + 1) / 4)
        const cells: string[] = []
        while (this.pos < this.bytes.length) {
          const subTag = this.bytes[this.pos]
          if (subTag === MTEF_TAG.END) {
            this.pos++
            break
          }
          const cell = this.readRecordV5(depth + 1)
          if (cell !== null && subTag === MTEF_TAG.LINE) {
            cells.push(cell)
          }
        }
        const matrixRows: string[] = []
        for (let r = 0; r < rows; r++) {
          matrixRows.push(cells.slice(r * cols, (r + 1) * cols).join(' & '))
        }
        return `\\begin{matrix}${matrixRows.join(' \\\\ ')}\\end{matrix}`
      }

      case MTEF_TAG.EMBELL: {
        const options = this.bytes[this.pos++] ?? 0
        if (options & 0x08) this.skipNudge()
        const emb = this.bytes[this.pos++] ?? 0
        return applyEmbellishment('', emb)
      }

      case MTEF_TAG.RULER:
        this.skipRuler()
        return ''

      case MTEF_TAG.FONT_STYLE_DEF:
        this.pos += 2 // font_def_index + char_style
        return ''

      case MTEF_TAG.SIZE: {
        const t = this.bytes[this.pos++] ?? 0
        if (t === 101) this.pos += 3
        else if (t === 100) this.pos += 2
        else this.pos += 1
        return ''
      }

      case MTEF_TAG.FULL:
      case MTEF_TAG.SUB:
      case MTEF_TAG.SUB2:
      case MTEF_TAG.SYM:
      case MTEF_TAG.SUBSYM:
        return ''

      case MTEF_TAG.COLOR:
        this.pos += 1 // color_def_index
        return ''

      case MTEF_TAG.COLOR_DEF: {
        const copt = this.bytes[this.pos++] ?? 0
        this.pos += copt & 0x01 ? 8 : 6
        if (copt & 0x04) {
          while (this.pos < this.bytes.length && this.bytes[this.pos] !== 0) this.pos++
          if (this.pos < this.bytes.length) this.pos++
        }
        return ''
      }

      case MTEF_TAG.FONT_DEF:
        this.skipFontDef()
        return ''

      case MTEF_TAG.EQN_PREFS:
        this.skipEqnPrefsV5()
        return ''

      case MTEF_TAG.ENCODING_DEF:
        while (this.pos < this.bytes.length && this.bytes[this.pos] !== 0) this.pos++
        if (this.pos < this.bytes.length) this.pos++
        return ''

      default:
        if (tag >= 100 && this.pos < this.bytes.length) {
          const len = this.bytes[this.pos++] ?? 0
          this.pos += len
        }
        return ''
    }
  }

  private readTemplateV5(depth: number): string {
    const options = this.bytes[this.pos++] ?? 0
    if (options & 0x08) this.skipNudge()
    const selector = this.bytes[this.pos++] ?? 0
    let variation = this.bytes[this.pos++] ?? 0
    if (variation & 0x80) {
      const v2 = this.bytes[this.pos++] ?? 0
      variation = (variation & 0x7f) | (v2 << 7)
    }
    this.pos++ // template-specific options

    const slots: string[] = []
    while (this.pos < this.bytes.length) {
      const nextTag = this.bytes[this.pos]
      if (nextTag === MTEF_TAG.END) {
        this.pos++
        break
      }
      if (nextTag === MTEF_TAG.LINE) {
        slots.push(this.readRecordV5(depth + 1) ?? '')
      } else {
        this.readRecordV5(depth + 1)
      }
    }

    const s0 = slots[0] ?? ''
    const s1 = slots[1] ?? ''
    const s2 = slots[2] ?? ''

    switch (selector) {
      case 0: // tmANGLE
        return `\\left\\langle ${s0} \\right\\rangle`
      case 1: // tmPAREN
        if (variation === 1) return `\\left( ${s0} \\right.`
        if (variation === 2) return `\\left. ${s0} \\right)`
        return `\\left( ${s0} \\right)`
      case 2: // tmBRACE
        if (variation === 1) return `\\left\\{ ${s0} \\right.`
        if (variation === 2) return `\\left. ${s0} \\right\\}`
        return `\\left\\{ ${s0} \\right\\}`
      case 3: // tmBRACK
        if (variation === 1) return `\\left[ ${s0} \\right.`
        if (variation === 2) return `\\left. ${s0} \\right]`
        return `\\left[ ${s0} \\right]`
      case 4: // tmBAR
        if (variation === 1) return `\\left| ${s0} \\right.`
        if (variation === 2) return `\\left. ${s0} \\right|`
        return `\\left| ${s0} \\right|`
      case 5: // tmDBAR
        return `\\left\\| ${s0} \\right\\|`
      case 6: // tmFLOOR
        return `\\left\\lfloor ${s0} \\right\\rfloor`
      case 7: // tmCEILING
        return `\\left\\lceil ${s0} \\right\\rceil`
      case 8: // tmOBRACK
      case 9: // tmINTERVAL
        return `\\left[ ${s0} \\right]`
      case 10: // tmROOT (slot 0 = radicand, slot 1 = nth degree)
        return s1 ? `\\sqrt[${s1}]{${s0}}` : `\\sqrt{${s0}}`
      case 11: // tmFRACT
        return `\\frac{${s0}}{${s1}}`
      case 12: // tmUBAR
        return `\\underline{${s0}}`
      case 13: // tmOBAR
        return `\\overline{${s0}}`
      case 14: // tmARROW
        return s0 ? `\\overrightarrow{${s0}}` : `\\xrightarrow{${s1}}`
      case 15: // tmINTEG
      case 21: { // tmINTOP
        const op =
          variation & 0x02 ? '\\iint' : variation & 0x04 ? '\\iiint' : variation & 0x08 ? '\\oint' : '\\int'
        const sub = s1 ? `_{${s1}}` : ''
        const sup = s2 ? `^{${s2}}` : ''
        return `${op}${sub}${sup} ${s0}`
      }
      case 16: // tmSUM
      case 17: // tmPROD
      case 18: // tmCOPROD
      case 19: // tmUNION
      case 20: // tmINTER
      case 22: { // tmSUMOP
        const op =
          selector === 17
            ? '\\prod'
            : selector === 18
              ? '\\coprod'
              : selector === 19
                ? '\\bigcup'
                : selector === 20
                  ? '\\bigcap'
                  : '\\sum'
        const sub = s1 ? `_{${s1}}` : ''
        const sup = s2 ? `^{${s2}}` : ''
        return `${op}${sub}${sup} ${s0}`
      }
      case 23: // tmLIM
        return `\\lim${s1 ? `_{${s1}}` : ''} ${s0}`
      case 24: // tmHBRACE
        return variation & 0x01 ? `\\overbrace{${s0}}^{${s1}}` : `\\underbrace{${s0}}_{${s1}}`
      case 27: // tmSUB
        return `_{${s0 || s1}}`
      case 28: // tmSUP
        return `^{${s1 || s0}}`
      case 29: // tmSUBSUP
        return `_{${s0}}^{${s1}}`
      case 31: // tmVEC
        return (variation & 0x03) === 3 ? `\\overleftrightarrow{${s0}}` : `\\overrightarrow{${s0}}`
      case 32: // tmTILDE
        return `\\widetilde{${s0}}`
      case 33: // tmHAT
      case 34: // tmARC
        return `\\widehat{${s0}}`
      case 37: // tmBOX
        return `\\boxed{${s0}}`
      default:
        return slots.filter(Boolean).join(' ')
    }
  }

  private skipEqnPrefsV5(): void {
    this.pos++ // options
    const skipNibbleArray = (count: number) => {
      let nibHi = true
      const readNib = () => {
        if (this.pos >= this.bytes.length) return 0x0f
        if (nibHi) {
          nibHi = false
          return (this.bytes[this.pos] >> 4) & 0x0f
        } else {
          nibHi = true
          return this.bytes[this.pos++] & 0x0f
        }
      }
      for (let i = 0; i < count; i++) {
        readNib() // unit type nibble
        while (readNib() !== 0x0f) {
          // value nibbles until 0x0F terminator
        }
      }
      if (!nibHi) this.pos++
    }
    const sc = this.bytes[this.pos++] ?? 0
    skipNibbleArray(sc)
    const spc = this.bytes[this.pos++] ?? 0
    skipNibbleArray(spc)
    const stc = this.bytes[this.pos++] ?? 0
    for (let i = 0; i < stc; i++) {
      const fIdx = this.bytes[this.pos++] ?? 0
      if (fIdx !== 0) this.pos++
    }
  }

  private skipNudge(): void {
    if (this.pos >= this.bytes.length) return
    const b1 = this.bytes[this.pos++]
    if (b1 === 128 && this.pos < this.bytes.length) {
      const b2 = this.bytes[this.pos]
      if (b2 === 128) {
        this.pos += 5 // 128 marker + 4 bytes offset
      } else {
        this.pos++
      }
    } else {
      if (this.pos < this.bytes.length) this.pos++
    }
  }

  private readLine(options: number, depth: number): string {
    // line spacing
    if (options & 0x04) {
      this.pos += 2
    }
    // ruler
    if (options & 0x02) {
      this.skipRuler()
    }
    // null line
    if (options & 0x01) {
      return ''
    }

    const items: string[] = []
    for (;;) {
      if (this.pos >= this.bytes.length) break
      const item = this.readRecord(depth + 1)
      if (item === null) break
      if (item) items.push(item)
    }

    return joinTokens(items)
  }

  private readChar(options: number): string {
    if (this.pos >= this.bytes.length) return ''
    const typeface = this.bytes[this.pos++]
    if (this.pos + 1 >= this.bytes.length) return ''
    const charCode = this.bytes[this.pos] | (this.bytes[this.pos + 1] << 8)
    this.pos += 2

    // Check for embellishments (flag 0x02 in v3 / 0x01 in v5)
    const embellishments: number[] = []
    if (options & 0x02 || (this.version >= 5 && options & 0x01)) {
      for (;;) {
        if (this.pos >= this.bytes.length) break
        const tag = this.version === 3 ? this.bytes[this.pos] & 0x0f : this.bytes[this.pos]
        if (tag === MTEF_TAG.END) {
          this.pos++
          break
        }
        if (tag === MTEF_TAG.EMBELL) {
          this.pos++
          if (this.version >= 5 && this.pos < this.bytes.length) this.pos++ // options
          if (this.pos < this.bytes.length) {
            embellishments.push(this.bytes[this.pos++])
          }
        } else {
          break
        }
      }
    }

    let out = this.mapCharacter(charCode, typeface)

    // Wrap with embellishments
    for (const emb of embellishments) {
      out = applyEmbellishment(out, emb)
    }

    return out
  }

  private mapCharacter(charCode: number, typeface: number): string {
    // Unicode direct lookup
    if (UNICODE_MAP[charCode]) {
      return UNICODE_MAP[charCode]
    }

    // Symbol / Greek font styles in MTEF v3 (in v5+, mtcode is already Unicode).
    // Note: typeface 3 is Variable (italic Latin letters like p, V, x), NOT Symbol.
    const isSymbol =
      this.version < 5 &&
      (typeface === 4 ||
        typeface === 5 ||
        typeface === -125 ||
        typeface === 131 ||
        typeface === 130)

    if (isSymbol) {
      if (GREEK_LOWER[charCode]) return GREEK_LOWER[charCode]
      if (GREEK_UPPER[charCode]) return GREEK_UPPER[charCode]
      if (SYMBOL_MAP[charCode]) return SYMBOL_MAP[charCode]
    }

    // ASCII printable
    if (charCode >= 0x20 && charCode <= 0x7e) {
      const ch = String.fromCharCode(charCode)
      if (ch === '{') return '\\{'
      if (ch === '}') return '\\}'
      if (ch === '%') return '\\%'
      if (ch === '$') return '\\$'
      if (ch === '&') return '\\&'
      if (ch === '#') return '\\#'
      if (ch === '_') return '\\_'
      if (ch === '^') return '\\textasciicircum '
      if (ch === '\\') return '\\backslash '
      return ch
    }

    // MathType MTCode / Symbol PUA spacing & Unicode whitespace
    if (charCode === 0xef00) {
      return ''
    }
    if (charCode >= 0xef01 && charCode <= 0xef08) {
      return '\\ '
    }
    if (charCode === 0x00a0 || charCode === 0xf020 || (charCode >= 0x2000 && charCode <= 0x200b)) {
      return '\\ '
    }
    // Suppress unmapped Private Use Area glyphs that otherwise render as '□'
    if (charCode >= 0xe000 && charCode <= 0xf8ff) {
      return ' '
    }

    // For non-symbol fonts, high-byte codes (> 0x7f) might still be from symbol table
    if (charCode >= 0x80 && SYMBOL_MAP[charCode]) {
      return SYMBOL_MAP[charCode]
    }

    // Unicode codepoint fallback
    if (charCode > 0x7e) {
      return String.fromCharCode(charCode)
    }

    return ''
  }

  private readTemplate(options: number, depth: number): string {
    if (this.pos >= this.bytes.length) return ''
    const selector = this.bytes[this.pos++]

    // Read variation (1 or 2 bytes)
    let variation = 0
    if (this.pos < this.bytes.length) {
      const v1 = this.bytes[this.pos++]
      variation = v1
      if (v1 & 0x80 && this.pos < this.bytes.length) {
        const v2 = this.bytes[this.pos++]
        variation = (v1 & 0x7f) | (v2 << 7)
      }
    }

    switch (selector) {
      case 11:
      case MTEF_TMPL.FRACT: {
        const num = this.readSlot(depth)
        const den = this.readSlot(depth)
        if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
        return `\\frac{${num}}{${den}}`
      }

      case 10:
      case MTEF_TMPL.ROOT: {
        const isNth = (variation & 0x01) === MTEF_VARIATION.tvROOT_NTH
        if (isNth) {
          const deg = this.readSlot(depth)
          const rad = this.readSlot(depth)
          if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
          return `\\sqrt[${deg}]{${rad}}`
        }
        const rad = this.readSlot(depth)
        if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
        return `\\sqrt{${rad}}`
      }

      case MTEF_TMPL.SCRIPT: {
        const isSup = (variation & 0x0f) === MTEF_VARIATION.tvSUPER
        const isSub = (variation & 0x0f) === MTEF_VARIATION.tvSUB
        const isSubSup = (variation & 0x10) !== 0 || (!isSup && !isSub)

        if (isSubSup) {
          const sub = this.readSlot(depth)
          const sup = this.readSlot(depth)
          if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
          return `_{${sub}}^{${sup}}`
        }
        if (isSup) {
          const sup = this.readSlot(depth)
          if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
          return `^{${sup}}`
        }
        const sub = this.readSlot(depth)
        if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
        return `_{${sub}}`
      }

      case MTEF_TMPL.PAREN: {
        const body = this.readSlot(depth)
        if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
        if (variation === MTEF_VARIATION.tvFENCE_LEFT) return `\\left( ${body} \\right.`
        if (variation === MTEF_VARIATION.tvFENCE_RIGHT) return `\\left. ${body} \\right)`
        return `\\left( ${body} \\right)`
      }

      case MTEF_TMPL.BRACK: {
        const body = this.readSlot(depth)
        if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
        if (variation === MTEF_VARIATION.tvFENCE_LEFT) return `\\left[ ${body} \\right.`
        if (variation === MTEF_VARIATION.tvFENCE_RIGHT) return `\\left. ${body} \\right]`
        return `\\left[ ${body} \\right]`
      }

      case MTEF_TMPL.BRACE: {
        const body = this.readSlot(depth)
        if (this.pos < this.bytes.length && this.bytes[this.pos] === MTEF_TAG.END) this.pos++
        if (variation === MTEF_VARIATION.tvFENCE_LEFT) return `\\left\\{ ${body} \\right.`
        if (variation === MTEF_VARIATION.tvFENCE_RIGHT) return `\\left. ${body} \\right\\}`
        return `\\left\\{ ${body} \\right\\}`
      }

      case MTEF_TMPL.ANGLE: {
        const body = this.readSlot(depth)
        return `\\left\\langle ${body} \\right\\rangle`
      }

      case MTEF_TMPL.BAR: {
        const body = this.readSlot(depth)
        return `\\left| ${body} \\right|`
      }

      case MTEF_TMPL.DBAR: {
        const body = this.readSlot(depth)
        return `\\left\\| ${body} \\right\\|`
      }

      case MTEF_TMPL.FLOOR: {
        const body = this.readSlot(depth)
        return `\\left\\lfloor ${body} \\right\\rfloor`
      }

      case MTEF_TMPL.CEILING: {
        const body = this.readSlot(depth)
        return `\\left\\lceil ${body} \\right\\rceil`
      }

      case MTEF_TMPL.SUM:
      case MTEF_TMPL.PROD:
      case MTEF_TMPL.COPROD:
      case MTEF_TMPL.UNION:
      case MTEF_TMPL.INTER: {
        const op =
          selector === MTEF_TMPL.SUM
            ? '\\sum'
            : selector === MTEF_TMPL.PROD
              ? '\\prod'
              : selector === MTEF_TMPL.COPROD
                ? '\\coprod'
                : selector === MTEF_TMPL.UNION
                  ? '\\bigcup'
                  : '\\bigcap'
        const lower = this.readSlot(depth)
        const upper = this.readSlot(depth)
        const sub = lower ? `_{${lower}}` : ''
        const sup = upper ? `^{${upper}}` : ''
        return `${op}${sub}${sup} `
      }

      case MTEF_TMPL.SINT:
      case MTEF_TMPL.DINT:
      case MTEF_TMPL.TINT:
      case MTEF_TMPL.SSINT:
      case MTEF_TMPL.DSINT:
      case MTEF_TMPL.TSINT: {
        const op =
          selector === MTEF_TMPL.SINT
            ? '\\int'
            : selector === MTEF_TMPL.DINT
              ? '\\iint'
              : selector === MTEF_TMPL.TINT
                ? '\\iiint'
                : '\\oint'
        const lower = this.readSlot(depth)
        const upper = this.readSlot(depth)
        const sub = lower ? `_{${lower}}` : ''
        const sup = upper ? `^{${upper}}` : ''
        return `${op}${sub}${sup} `
      }

      case MTEF_TMPL.UBAR: {
        const body = this.readSlot(depth)
        return `\\underline{${body}}`
      }

      case MTEF_TMPL.OBAR: {
        const body = this.readSlot(depth)
        return `\\overline{${body}}`
      }

      case MTEF_TMPL.UHBRACE: {
        const body = this.readSlot(depth)
        return `\\overbrace{${body}}`
      }

      case MTEF_TMPL.LHBRACE: {
        const body = this.readSlot(depth)
        return `\\underbrace{${body}}`
      }

      case MTEF_TMPL.LARROW: {
        const body = this.readSlot(depth)
        return `\\overleftarrow{${body}}`
      }

      case MTEF_TMPL.RARROW: {
        const body = this.readSlot(depth)
        return `\\overrightarrow{${body}}`
      }

      case MTEF_TMPL.BARROW: {
        const body = this.readSlot(depth)
        return `\\overleftrightarrow{${body}}`
      }

      default: {
        // Generic fallback: read single slot
        const body = this.readSlot(depth)
        return body
      }
    }
  }

  private readSlot(depth: number): string {
    if (this.pos >= this.bytes.length) return ''
    const item = this.readRecord(depth + 1)
    return item ?? ''
  }

  private readPile(options: number, depth: number): string {
    const lines: string[] = []
    for (;;) {
      if (this.pos >= this.bytes.length) break
      const line = this.readRecord(depth + 1)
      if (line === null) break
      if (line) lines.push(line)
    }
    if (lines.length <= 1) return lines.join('')
    return `\\begin{aligned}${lines.join(' \\\\ ')}\\end{aligned}`
  }

  private readMatrix(options: number, depth: number): string {
    if (this.pos + 1 >= this.bytes.length) return ''
    const rows = this.bytes[this.pos++] || 1
    const cols = this.bytes[this.pos++] || 1

    // column alignments & row alignments
    this.pos += cols // column partitions/alignments
    this.pos += rows // row partitions/alignments

    const matrixRows: string[][] = []
    for (let r = 0; r < rows; r++) {
      const rowItems: string[] = []
      for (let c = 0; c < cols; c++) {
        rowItems.push(this.readSlot(depth) || '')
      }
      matrixRows.push(rowItems)
    }

    // Consume remaining END if present
    if (this.pos < this.bytes.length) {
      const tag = this.version === 3 ? this.bytes[this.pos] & 0x0f : this.bytes[this.pos]
      if (tag === MTEF_TAG.END) this.pos++
    }

    const rowStrings = matrixRows.map((r) => r.join(' & '))
    return `\\begin{matrix}${rowStrings.join(' \\\\ ')}\\end{matrix}`
  }

  private readEmbell(): string {
    if (this.pos >= this.bytes.length) return ''
    const emb = this.bytes[this.pos++]
    return applyEmbellishment('', emb)
  }

  private skipFontStyleDef(): void {
    if (this.pos >= this.bytes.length) return
    this.pos++ // font index
    while (this.pos < this.bytes.length && this.bytes[this.pos] !== 0) {
      this.pos++
    }
    if (this.pos < this.bytes.length) this.pos++ // null terminator
  }

  private skipSize(): void {
    if (this.pos >= this.bytes.length) return
    const sizeCode = this.bytes[this.pos++]
    if (sizeCode === 100 && this.pos + 1 < this.bytes.length) {
      this.pos += 2 // explicit 16-bit point size
    }
  }

  private skipFontDef(): void {
    if (this.pos >= this.bytes.length) return
    this.pos++ // font enc
    while (this.pos < this.bytes.length && this.bytes[this.pos] !== 0) {
      this.pos++
    }
    if (this.pos < this.bytes.length) this.pos++ // null terminator
  }

  private skipColor(): void {
    if (this.pos >= this.bytes.length) return
    this.pos += 4 // RGB / CMYK values
  }

  private skipRuler(): void {
    if (this.pos >= this.bytes.length) return
    const nStops = this.bytes[this.pos++]
    this.pos += nStops * 3 // 3 bytes per tab stop
  }
}

function applyEmbellishment(base: string, emb: number): string {
  const target = base || ''
  switch (emb) {
    case MTEF_EMBELL.DOT:
      return `\\dot{${target}}`
    case MTEF_EMBELL.DDOT:
      return `\\ddot{${target}}`
    case MTEF_EMBELL.TDOT:
      return `\\dddot{${target}}`
    case MTEF_EMBELL.PRIME:
      return `${target}'`
    case MTEF_EMBELL.DPRIME:
      return `${target}''`
    case MTEF_EMBELL.TPRIME:
      return `${target}'''`
    case MTEF_EMBELL.TILDE:
      return `\\tilde{${target}}`
    case MTEF_EMBELL.HAT:
      return `\\hat{${target}}`
    case MTEF_EMBELL.NOT:
      return `\\not{${target}}`
    case MTEF_EMBELL.RARROW:
      return `\\vec{${target}}`
    case MTEF_EMBELL.LARROW:
      return `\\overleftarrow{${target}}`
    case MTEF_EMBELL.BARROW:
      return `\\overleftrightarrow{${target}}`
    case MTEF_EMBELL.MBAR:
    case MTEF_EMBELL.OBAR:
      return `\\bar{${target}}`
    default:
      return target
  }
}

function joinTokens(tokens: string[]): string {
  let out = ''
  for (const tok of tokens) {
    if (!tok) continue
    // Add space between consecutive backslash control sequences or control word + identifier
    if (
      out.endsWith('\\') ||
      (tok.startsWith('\\') && /[a-zA-Z]$/.test(out)) ||
      (/\\[a-zA-Z]+$/.test(out) && /^[a-zA-Z]/.test(tok))
    ) {
      out += ' '
    }
    out += tok
  }
  return out
}

function cleanLatex(latex: string): string {
  return latex
    .replace(/\s+/g, ' ')
    .replace(/\s*([+=\-*/])\s*/g, ' $1 ')
    .replace(/\s*([_^])\s*/g, '$1')
    .replace(/\\left\s+/g, '\\left')
    .replace(/\\right\s+/g, '\\right')
    .replace(/\{\s+/g, '{')
    .replace(/\s+\}/g, '}')
    .trim()
}

/**
 * Convert an extracted MTEF byte stream into clean LaTeX.
 */
export function mtefToLatex(mtefBytes: Uint8Array): string {
  if (!mtefBytes || mtefBytes.length === 0) return ''
  const parser = new MtefParser(mtefBytes)
  return parser.parse()
}

/**
 * High-level helper: extracts MTEF payload from embedded oleObject.bin bytes
 * and decodes it directly into LaTeX. Returns null if not a recognized equation.
 */
export function oleEquationToLatex(binBytes: Uint8Array): string | null {
  const mtef = extractMtefFromOle(binBytes)
  if (!mtef) return null
  const latex = mtefToLatex(mtef)
  return latex || null
}
