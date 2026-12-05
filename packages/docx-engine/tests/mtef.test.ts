import { describe, expect, it } from 'vitest'
import {
  extractMtefFromOle,
  mtefToLatex,
  oleEquationToLatex,
  latexToOmml,
  ommlToMathML,
  parseDocx,
} from '../src/index'
import * as CFB from 'cfb'
import JSZip from 'jszip'

/**
 * Helper to construct an MTEF v3/v5 stream:
 * Byte 0: version (3 or 5)
 * Byte 1: platform (0 = Windows)
 * Byte 2: product (0 = MathType, 1 = Equation Editor)
 * Byte 3: product version
 * Byte 4: product subversion
 */
function makeMtefHeader(version = 3, platform = 0, product = 1): number[] {
  return [version, platform, product, 1, 0]
}

/**
 * 28-byte EQNOLEFILEHDR:
 * cbHdr (2 bytes, 0x001C)
 * version (4 bytes, 0x00020000)
 * cf (2 bytes)
 * cbObject (4 bytes)
 * reserved (16 bytes)
 */
function makeEqnOleHeader(): number[] {
  const hdr = new Array(28).fill(0)
  hdr[0] = 0x1c
  hdr[1] = 0x00
  hdr[2] = 0x00
  hdr[3] = 0x00
  hdr[4] = 0x02
  hdr[5] = 0x00
  return hdr
}

describe('MTEF Extraction and Parsing', () => {
  it('returns null for empty or invalid buffer', () => {
    expect(extractMtefFromOle(new Uint8Array(0))).toBeNull()
    expect(oleEquationToLatex(new Uint8Array(0))).toBeNull()
    expect(extractMtefFromOle(new Uint8Array([1, 2, 3]))).toBeNull()
  })

  it('extracts MTEF from raw stream with version header', () => {
    const raw = new Uint8Array([
      ...makeMtefHeader(3),
      1, // LINE (type 1, options 0)
      2, // CHAR (type 2, options 0)
      2, // typeface = 2 (variable)
      0x41, 0x00, // charCode 'A'
      0, // END line
    ])
    const extracted = extractMtefFromOle(raw)
    expect(extracted).not.toBeNull()
    expect(extracted![0]).toBe(3) // MTEF v3
    const latex = mtefToLatex(extracted!)
    expect(latex).toBe('A')
  })

  it('extracts MTEF from buffer with EQNOLEFILEHDR', () => {
    const raw = new Uint8Array([
      ...makeEqnOleHeader(),
      ...makeMtefHeader(3),
      1, // LINE
      2, // CHAR
      2, // typeface = 2 (variable)
      0x58, 0x00, // charCode 'X'
      0, // END line
    ])
    const extracted = extractMtefFromOle(raw)
    expect(extracted).not.toBeNull()
    expect(extracted![0]).toBe(3)
    const latex = mtefToLatex(extracted!)
    expect(latex).toBe('X')
  })

  it('extracts MTEF from OLE CFB compound file containing "Equation Native"', () => {
    const mtefPayload = new Uint8Array([
      ...makeEqnOleHeader(),
      ...makeMtefHeader(3),
      1, // LINE
      2, // CHAR
      2, // typeface = 2
      0x65, 0x00, // 'e'
      0, // END line
    ])

    const cfb = CFB.utils.cfb_new()
    CFB.utils.cfb_add(cfb, 'Equation Native', mtefPayload)
    const cfbBytes = CFB.write(cfb, { type: 'buffer' })

    const latex = oleEquationToLatex(new Uint8Array(cfbBytes))
    expect(latex).toBe('e')
  })

  it('parses fraction template', () => {
    // Fraction template: TMPL tag = 3, selector = 14 (FRACT), variation = 0
    const mtef = new Uint8Array([
      ...makeMtefHeader(3),
      1, // LINE (root)
      3, // TMPL
      14, // selector: FRACT
      0, // variation: 0
      1, // LINE (numerator)
      2, // CHAR 'a'
      2, // typeface: variable
      0x61, 0x00,
      0, // END numerator
      1, // LINE (denominator)
      2, // CHAR 'b'
      2, // typeface: variable
      0x62, 0x00,
      0, // END denominator
      0, // END root line
    ])

    const latex = mtefToLatex(mtef)
    expect(latex).toBe('\\frac{a}{b}')
  })

  it('parses square root template', () => {
    // Root template: TMPL tag = 3, selector = 13 (ROOT), variation = 0
    const mtef = new Uint8Array([
      ...makeMtefHeader(3),
      1, // LINE (root)
      3, // TMPL
      13, // ROOT
      0, // variation = 0 (square root)
      1, // LINE (radicand)
      2, // CHAR 'x'
      2, // typeface: variable
      0x78, 0x00,
      0, // END radicand
      0, // END root line
    ])

    const latex = mtefToLatex(mtef)
    expect(latex).toBe('\\sqrt{x}')
  })

  it('parses subscripts and superscripts', () => {
    // Script template: TMPL tag = 3, selector = 15 (SCRIPT)
    // variation: tvSUPER = 1 (superscript)
    const mtefSup = new Uint8Array([
      ...makeMtefHeader(3),
      1, // LINE
      2, // CHAR 'x'
      2, // typeface: variable
      0x78, 0x00,
      3, // TMPL
      15, // SCRIPT
      1, // variation tvSUPER (1 = superscript)
      1, // LINE (superscript slot)
      2, // CHAR '2'
      7, // typeface: number
      0x32, 0x00,
      0, // END superscript line
      0, // END root line
    ])

    const latex = mtefToLatex(mtefSup)
    expect(latex).toBe('x^{2}')
  })

  it('parses parentheses delimiters', () => {
    // Paren template: TMPL tag = 3, selector = 1 (PAREN)
    const mtef = new Uint8Array([
      ...makeMtefHeader(3),
      1, // LINE
      3, // TMPL
      1, // PAREN
      0, // variation = 0
      1, // LINE inside parens
      2, // CHAR 'x'
      2, // typeface: variable
      0x78, 0x00,
      0, // END line inside parens
      0, // END root line
    ])

    const latex = mtefToLatex(mtef)
    expect(latex).toBe('\\left( x \\right)')
  })

  it('converts parsed LaTeX to OMML and MathML', () => {
    const latex = '\\frac{a}{b}'
    const omml = latexToOmml(latex)
    expect(omml).toContain('<m:f>')
    expect(omml).toContain('<m:num>')
    expect(omml).toContain('<m:den>')

    const mathml = ommlToMathML(`<m:oMath>${omml}</m:oMath>`)
    expect(mathml).toContain('<mfrac>')
  })

  it('parses MTEF v5 (DSMT7) streams with EQN_PREFS, ENCODING_DEF, FONT_DEF, fractions, and Greek', () => {
    const dsmt7FractHex =
      '050100070444534d543700011357696e416c6c4261736963436f6465506167657300110554696d6573204e657720526f6d616e00110353796d626f6c001105436f7572696572204e65770011044d5420457874726100120008213f27f25f218f212f475f4150f21f1e4150f4150f4100f445f425f48f425f4100f4100f435f4100f48f45f42a5f48f48f4100f4100f40f48f417f48f4100f412a5f445f45f45f45f45f410f0c01020102010202020200020001010100030001000400000a010003000b000001000200837000000100020083560000000000'
    const dsmt7PiHex =
      '050100070444534d543700011357696e416c6c4261736963436f6465506167657300110554696d6573204e657720526f6d616e00110353796d626f6c001105436f7572696572204e65770011044d5420457874726100120008213f458f442f4150f4100f475f4150f21f1e4150f4150f4100f445f425f48f425f4100f4100f435f4100f48f45f42a5f48f48f4100f4100f40f48f417f48f4100f412a5f445f45f45f45f45f410f0c01000100010002000200020001010100030001000400000a0100020484c003700204863d003d02008833000200822c00020088310002008834000000'
    expect(mtefToLatex(new Uint8Array(Buffer.from(dsmt7FractHex, 'hex')))).toBe('\\frac{p}{V}')
    expect(mtefToLatex(new Uint8Array(Buffer.from(dsmt7PiHex, 'hex')))).toBe('\\pi = 3,14')
  })
})

describe('DOCX Legacy OLE Equation Integration', () => {
  it('parses embedded OLE equation in DOCX into standard Equation block and exports m:oMath', async () => {
    // Construct a minimal DOCX zip with word/document.xml, word/_rels/document.xml.rels,
    // and word/embeddings/oleObject1.bin containing Equation 3.0 MTEF
    const zip = new JSZip()

    // 1. Embedded OLE equation object (CFB with Equation Native)
    const mtefPayload = new Uint8Array([
      ...makeEqnOleHeader(),
      ...makeMtefHeader(3),
      1, // LINE (root)
      3, // TMPL
      14, // FRACT
      0, // variation = 0
      1, // LINE (numerator)
      2, // CHAR '1'
      7, // typeface: number
      0x31, 0x00,
      0, // END numerator
      1, // LINE (denominator)
      2, // CHAR '2'
      7, // typeface: number
      0x32, 0x00,
      0, // END denominator
      0, // END root line
    ])

    const cfb = CFB.utils.cfb_new()
    CFB.utils.cfb_add(cfb, 'Equation Native', mtefPayload)
    const oleBin = new Uint8Array(CFB.write(cfb, { type: 'buffer' }))
    zip.file('word/embeddings/oleObject1.bin', oleBin)

    // 2. Document XML with <o:OLEObject> referencing rId1
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r>
        <w:object>
          <v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:24pt;height:18pt"/>
          <o:OLEObject Type="Embed" ProgID="Equation.3" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_12345" r:id="rId1"/>
        </w:object>
      </w:r>
    </w:p>
  </w:body>
</w:document>`
    zip.file('word/document.xml', documentXml)

    // 3. Relationships pointing rId1 to embeddings/oleObject1.bin
    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>
</Relationships>`
    zip.file('word/_rels/document.xml.rels', relsXml)

    // Add minimal content types and styles
    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`)

    const docxBytes = await zip.generateAsync({ type: 'uint8array' })
    const parsed = await parseDocx(docxBytes)

    // Find the equation block
    const eqBlock = parsed.blocks.find((b) => b.label === 'Equation')
    expect(eqBlock).toBeDefined()
    expect(eqBlock?.formulaDisplay).toBeDefined()
    expect(eqBlock?.formulaDisplay?.latex).toBe('\\frac{1}{2}')
    expect(eqBlock?.formulaDisplay?.mathml).toContain('<mfrac>')
    expect(eqBlock?.formulaDisplay?.omml).toContain('<m:f>')
    expect(eqBlock?.originalXml).toContain('<m:oMathPara>')
    expect(eqBlock?.originalXml).toContain('<m:oMath>')
  })

  it('parses inline embedded OLE equation mixed with text into Run.math', async () => {
    const zip = new JSZip()

    const mtefPayload = new Uint8Array([
      ...makeEqnOleHeader(),
      ...makeMtefHeader(3),
      1, // LINE (root)
      2, // CHAR 'E'
      2, // variable
      0x45, 0x00,
      2, // CHAR '='
      5, // symbol
      0x3d, 0x00,
      2, // CHAR 'm'
      2,
      0x6d, 0x00,
      2, // CHAR 'c'
      2,
      0x63, 0x00,
      3, // TMPL
      15, // SCRIPT
      1, // superscript
      1,
      2, // CHAR '2'
      7, // number
      0x32, 0x00,
      0,
      0, // END root line
    ])

    const cfb = CFB.utils.cfb_new()
    CFB.utils.cfb_add(cfb, 'Equation Native', mtefPayload)
    const oleBin = new Uint8Array(CFB.write(cfb, { type: 'buffer' }))
    zip.file('word/embeddings/oleObject1.bin', oleBin)

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r><w:t>Given that </w:t></w:r>
      <w:r>
        <w:object>
          <v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:24pt;height:18pt"/>
          <o:OLEObject Type="Embed" ProgID="Equation.3" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_12345" r:id="rId1"/>
        </w:object>
      </w:r>
      <w:r><w:t> holds universally.</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`
    zip.file('word/document.xml', documentXml)

    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>
</Relationships>`
    zip.file('word/_rels/document.xml.rels', relsXml)

    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`)

    const docxBytes = await zip.generateAsync({ type: 'uint8array' })
    const parsed = await parseDocx(docxBytes)

    const paraBlock = parsed.blocks[0]
    expect(paraBlock).toBeDefined()
    expect(paraBlock.runs).toBeDefined()

    const mathRun = paraBlock.runs?.find((r) => r.math)
    expect(mathRun).toBeDefined()
    expect(mathRun?.math?.latex).toBe('E = mc^{2}')
    expect(mathRun?.math?.omml).toContain('<m:oMath>')
    expect(mathRun?.math?.mathml).toContain('<math')
  })

  it('correctly parses variables p and V in fraction without converting to greek pi/varpi', () => {
    // Template fraction with selector 11, numerator 'p' (0x70) with typeface 3 (variable),
    // denominator 'V' (0x56) with typeface 3 (variable)
    const mtef = new Uint8Array([
      ...makeMtefHeader(3),
      1, // LINE (root)
      3, // TMPL
      11, // selector: FRACT (11)
      0, // variation: 0
      1, // LINE (numerator)
      2, // CHAR 'p'
      3, // typeface: 3 (variable)
      0x70, 0x00,
      0, // END numerator
      1, // LINE (denominator)
      2, // CHAR 'V'
      3, // typeface: 3 (variable)
      0x56, 0x00,
      0, // END denominator
      0, // END template
      0, // END root line
    ])

    const latex = mtefToLatex(mtef)
    expect(latex).toBe('\\frac{p}{V}')
    expect(latex).not.toContain('\\pi')
    expect(latex).not.toContain('\\varpi')
  })
})
