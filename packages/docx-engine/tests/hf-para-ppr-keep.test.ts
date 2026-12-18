import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx, type HfParagraph } from '../src/index'
import { buildDocx } from './helpers/build-docx'

/**
 * An edited footer paragraph keeps its source pPr: the parsed format holds
 * values resolved through the style chain, and writing them all back as direct
 * formatting dropped w:pStyle, so the paragraph took Normal's w:after="200"
 * on the next open.
 */

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="200" w:line="276" w:lineRule="auto"/>' +
  '</w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/></w:tabs>' +
  '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>' +
  '</w:styles>'

const SOURCE_PPR = '<w:pPr><w:pStyle w:val="Footer"/><w:jc w:val="center"/></w:pPr>'

async function styledFooterDoc() {
  const bytes = await buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    stylesXml: STYLES,
    footerXml: `<w:p>${SOURCE_PPR}<w:r><w:t xml:space="preserve">Trang 1</w:t></w:r></w:p>`,
  })
  return parseDocx(bytes)
}

async function saveFooter(
  parsed: Awaited<ReturnType<typeof parseDocx>>,
  edit: (p: HfParagraph) => HfParagraph,
) {
  const saved = await saveDocx(
    parsed,
    [{ kind: 'original', docxIndex: parsed.blocks[0].docxIndex! }],
    { footer: { text: parsed.footerText!, paras: parsed.footerParas!.map(edit) } },
  )
  const zip = await JSZip.loadAsync(saved)
  return { saved, xml: await zip.file('word/footer1.xml')!.async('string') }
}

describe('edited header/footer paragraph keeps its pPr', () => {
  it('a run-only edit writes the source pPr back byte for byte', async () => {
    const parsed = await styledFooterDoc()
    const { saved, xml } = await saveFooter(parsed, (p) => ({
      ...p,
      runs: p.runs.map((r) => ({ ...r, sizeHalfPoints: 26 })),
    }))
    expect(xml).toContain(`<w:p>${SOURCE_PPR}<w:r><w:rPr><w:sz w:val="26"/>`)
    expect(xml).not.toContain('w:after="200"')
    // reopened, it still lays out with the Footer style's spacing, and saving again keeps it
    const reparsed = await parseDocx(saved)
    expect(reparsed.footerParas![0].spaceAfter ?? 0).toBe(0)
    expect(reparsed.footerParas![0].runs[0].sizeHalfPoints).toBe(26)
    const again = await saveFooter(reparsed, (p) => ({ ...p, runs: [{ text: 'Trang 2' }] }))
    expect(again.xml).toContain(`<w:p>${SOURCE_PPR}<w:r>`)
    expect(again.xml).not.toContain('w:after="200"')
  })

  it('an alignment change rewrites only w:jc and keeps w:pStyle', async () => {
    const parsed = await styledFooterDoc()
    const { xml } = await saveFooter(parsed, (p) => ({ ...p, align: 'right' }))
    expect(xml).toContain('<w:pPr><w:pStyle w:val="Footer"/><w:jc w:val="right"/></w:pPr>')
    expect(xml).not.toContain('<w:spacing')
    expect(xml).not.toContain('<w:tabs>')
  })

  it('a spacing change writes w:spacing next to the kept w:pStyle', async () => {
    const parsed = await styledFooterDoc()
    const { saved, xml } = await saveFooter(parsed, (p) => ({ ...p, spaceAfter: 120 }))
    expect(xml).toMatch(/<w:pPr><w:pStyle w:val="Footer"\/><w:spacing [^>]*w:after="120"/)
    expect((await parseDocx(saved)).footerParas![0].spaceAfter).toBe(120)
  })

  it('a paragraph with no pPr in the source gains none from resolved values', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
        stylesXml: STYLES,
        footerXml: '<w:p><w:r><w:t>plain</w:t></w:r></w:p>',
      }),
    )
    expect(parsed.footerParas![0].spaceAfter).toBe(200)
    const { xml } = await saveFooter(parsed, (p) => ({ ...p, runs: [{ text: 'edited' }] }))
    expect(xml).toContain('<w:p><w:r><w:t xml:space="preserve">edited</w:t></w:r></w:p>')
  })
})
