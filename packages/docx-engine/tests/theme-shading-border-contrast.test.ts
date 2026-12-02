import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/parse'

async function buildThemedTableDocx(bodyXml: string, stylesXml = ''): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/contentTypes">' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'word/theme/theme1.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">' +
      '<a:themeElements><a:clrScheme name="Office">' +
      '<a:dk1><a:srgbClr val="000000"/></a:dk1>' +
      '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
      '<a:dk2><a:srgbClr val="44546A"/></a:dk2>' +
      '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
      '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
      '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
      '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>' +
      '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
      '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>' +
      '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
      '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
      '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
      '</a:clrScheme></a:themeElements></a:theme>',
  )
  zip.file(
    'word/styles.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      stylesXml +
      '</w:styles>',
  )
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      `<w:body>${bodyXml}</w:body>` +
      '</w:document>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

describe('table theme shading and border color resolution', () => {
  it('resolves w:themeFill and w:themeColor on table cells, borders, and table styles', async () => {
    const stylesXml =
      '<w:style w:type="table" w:styleId="GridAccent">' +
      '<w:tblPr><w:tblBorders>' +
      '<w:top w:val="single" w:sz="6" w:color="DEAD00" w:themeColor="accent1"/>' +
      '</w:tblBorders></w:tblPr>' +
      '<w:tblStylePr w:type="firstRow"><w:tcPr>' +
      '<w:shd w:val="clear" w:fill="DEAD00" w:themeFill="accent1" w:themeFillShade="BF"/>' +
      '</w:tcPr></w:tblStylePr>' +
      '</w:style>'

    const bodyXml =
      '<w:tbl><w:tblPr><w:tblStyle w:val="GridAccent"/>' +
      '<w:tblBorders><w:bottom w:val="single" w:sz="8" w:color="auto" w:themeColor="accent2"/></w:tblBorders>' +
      '</w:tblPr>' +
      '<w:tr><w:tc><w:tcPr>' +
      '<w:shd w:val="clear" w:fill="DEAD00" w:themeFill="accent1"/>' +
      '<w:tcBorders><w:left w:val="single" w:sz="4" w:color="DEAD00" w:themeColor="accent6"/></w:tcBorders>' +
      '</w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>'

    const doc = await parseDocx(await buildThemedTableDocx(bodyXml, stylesXml))
    const table = doc.blocks[0].table!
    expect(table.borders?.bottom?.color).toBe('ED7D31')
    expect(table.rows[0][0].fill).toBe('4472C4')
    expect(table.rows[0][0].borders?.left?.color).toBe('70AD47')

    const style = doc.styles?.get('GridAccent')
    expect(style?.tableDisplay?.borders?.top?.color).toBe('4472C4')
    expect(style?.tableDisplay?.firstRow?.fill).toBe('2F5496')
  })
})
