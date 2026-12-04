import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { buildBlankDocx, parseDocx, saveDocx } from '../src/index'

describe('saveDocx root XML namespace binding', () => {
  it('declares unbound wp14/w14/wps prefixes on a blank document root and lists ignorable extensions in mc:Ignorable', async () => {
    const doc = await parseDocx(await buildBlankDocx())
    const drawingWithWp14 =
      '<w:p><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0" wp14:anchorId="05D7DE64" wp14:editId="05D7DE65">' +
      '<wp:extent cx="100000" cy="100000"/>' +
      '<wp:docPr id="1" name="Picture 1"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="rId10"><a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}">' +
      '<a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"/>' +
      '</a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
      '</a:graphicData></a:graphic>' +
      '<wp14:sizeRelV relativeFrom="margin"><wp14:pctHeight>0</wp14:pctHeight></wp14:sizeRelV>' +
      '</wp:inline></w:drawing></w:r></w:p>'

    const saved = await saveDocx(doc, [{ kind: 'xml', xml: drawingWithWp14 }])
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('word/document.xml')!.async('string')

    expect(xml).toContain(
      'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"',
    )
    expect(xml).toContain('xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"')
    expect(xml).toMatch(/mc:Ignorable="[^"]*\bwp14\b/)
    // Locally declared a14:useLocalDpi does not need a duplicate root declaration
    expect(xml).not.toMatch(/<w:document[^>]*xmlns:a14=/)
  })

  it('binds unbound w14/wp14 prefixes on generated header/footer parts', async () => {
    const doc = await parseDocx(await buildBlankDocx())
    const saved = await saveDocx(doc, [{ kind: 'original', docxIndex: 0 }], {
      header: {
        text: 'Header',
        paras: [
          {
            runs: [
              {
                text: '',
                image: {
                  dataUrl: '',
                  xml:
                    '<w:drawing><wp:inline wp14:anchorId="12345678"><wp:extent cx="100" cy="100"/>' +
                    '<wp:docPr id="1" name="P"/><a:graphic/></wp:inline></w:drawing>',
                },
              },
            ],
          },
        ],
      },
    })
    const zip = await JSZip.loadAsync(saved)
    const hdr = await zip.file('word/header1.xml')!.async('string')
    expect(hdr).toContain(
      'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"',
    )
    expect(hdr).toMatch(/mc:Ignorable="[^"]*\bwp14\b/)
  })
})
