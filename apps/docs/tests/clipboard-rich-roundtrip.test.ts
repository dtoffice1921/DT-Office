import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { DOMParser as PmDOMParser, Slice } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import { buildBlankDocx, parseDocx, saveDocx } from '@genoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  adaptPastedSliceForTarget,
  createClipboardSerializer,
  setClipboardDocSession,
} from '../src/renderer/editor/clipboard-roundtrip'
import { isForeignPasteHtml } from '../src/renderer/editor/paste-web-html'
import { pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'

const TINY_PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

function serializeRangeToHtml(editor: Editor): string {
  const serializer = createClipboardSerializer(editor.schema, () => editor.view.dom)
  const div = document.createElement('div')
  div.appendChild(serializer.serializeFragment(editor.state.doc.content))
  return div.innerHTML
}

function parseHtmlWithSchema(editor: Editor, html: string) {
  const dom = new DOMParser().parseFromString(html, 'text/html')
  return PmDOMParser.fromSchema(editor.schema).parse(dom.body)
}

describe('copy/paste lossless round-trip for images, embedded content, and tables', () => {
  it('preserves block images, inline images, inline math, equations, charts, textboxes, and tables', () => {
    setClipboardDocSession('session-A')
    const source = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: [
              { type: 'text', text: 'Before ' },
              {
                type: 'docInlineImage',
                attrs: {
                  dataUrl: TINY_PNG,
                  widthPx: 64,
                  heightPx: 48,
                  xml: '<w:drawing><wp:inline/></w:drawing>',
                  rotDeg: 90,
                  flipH: true,
                },
              },
              { type: 'text', text: ' and ' },
              {
                type: 'docInlineMath',
                attrs: {
                  omml: '<m:oMath><m:r><m:t>x^2</m:t></m:r></m:oMath>',
                  latex: 'x^2',
                  text: 'x^2',
                  sizeHalfPoints: 24,
                },
              },
              {
                type: 'docRuby',
                attrs: { base: '漢字', rt: 'かんじ', xml: '<w:ruby/>' },
              },
            ],
          },
          {
            type: 'docProtected',
            attrs: {
              docxIndex: 3,
              blockType: 'image',
              label: 'Image',
              imageDataUrl: TINY_PNG,
              imageWidthPx: 240,
              imageHeightPx: 120,
              imageAlign: 'center',
              imageWrap: 'square',
              imageRotDeg: 180,
              imageFlipV: true,
              imageBorder: { color: 'FF0000', widthPt: 1.5 },
            },
          },
          {
            type: 'docProtected',
            attrs: {
              docxIndex: 4,
              blockType: 'passthrough',
              label: 'Equation',
              formulaDisplay: { latex: 'E=mc^2', tokens: ['E=mc^2'] },
              genXml: '<w:p><m:oMathPara><m:oMath/></m:oMathPara></w:p>',
            },
          },
          {
            type: 'docProtected',
            attrs: {
              docxIndex: 5,
              blockType: 'passthrough',
              label: 'Chart',
              chartDisplay: {
                kind: 'bar',
                title: 'Sales',
                categories: ['Q1', 'Q2'],
                series: [{ name: 'Rev', values: [10, 20] }],
              },
              genChart: {
                kind: 'bar',
                title: 'Sales',
                categories: ['Q1', 'Q2'],
                series: [{ name: 'Rev', values: [10, 20] }],
              },
            },
          },
          {
            type: 'docTable',
            attrs: {
              docxIndex: 6,
              tblAlign: 'center',
              widthPx: 320,
              colWidthsPct: [40, 60],
              tblFill: 'F2F2F2',
            },
            content: [
              {
                type: 'docTableRow',
                attrs: { repeatHeader: true, cantSplit: true, heightTwips: 480 },
                content: [
                  {
                    type: 'docTableCell',
                    attrs: { fill: 'D9EAF7', vAlign: 'center' },
                    content: [
                      {
                        type: 'docParagraph',
                        content: [{ type: 'text', text: 'Header 1' }],
                      },
                    ],
                  },
                  {
                    type: 'docTableCell',
                    attrs: { fill: 'D9EAF7', vAlign: 'bottom' },
                    content: [
                      {
                        type: 'docParagraph',
                        content: [{ type: 'text', text: 'Header 2' }],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    })

    const html = serializeRangeToHtml(source)
    expect(isForeignPasteHtml(html)).toBe(false)

    // Same-document paste preserves all payloads and docxIndex anchors
    const parsedSameDoc = parseHtmlWithSchema(source, html)

    // 1. Inline image + inline math + ruby
    const para = parsedSameDoc.child(0)
    const inlineImg = para.child(1)
    expect(inlineImg.type.name).toBe('docInlineImage')
    expect(inlineImg.attrs).toMatchObject({
      dataUrl: TINY_PNG,
      widthPx: 64,
      heightPx: 48,
      xml: '<w:drawing><wp:inline/></w:drawing>',
      rotDeg: 90,
      flipH: true,
    })
    const inlineMath = para.child(3)
    expect(inlineMath.type.name).toBe('docInlineMath')
    expect(inlineMath.attrs).toMatchObject({
      omml: '<m:oMath><m:r><m:t>x^2</m:t></m:r></m:oMath>',
      latex: 'x^2',
      text: 'x^2',
      sizeHalfPoints: 24,
    })
    const ruby = para.child(4)
    expect(ruby.type.name).toBe('docRuby')
    expect(ruby.attrs).toMatchObject({ base: '漢字', rt: 'かんじ', xml: '<w:ruby/>' })

    // 2. Block image
    const blockImg = parsedSameDoc.child(1)
    expect(blockImg.type.name).toBe('docProtected')
    expect(blockImg.attrs).toMatchObject({
      docxIndex: 3,
      blockType: 'image',
      imageDataUrl: TINY_PNG,
      imageWidthPx: 240,
      imageHeightPx: 120,
      imageAlign: 'center',
      imageWrap: 'square',
      imageRotDeg: 180,
      imageFlipV: true,
      imageBorder: { color: 'FF0000', widthPt: 1.5 },
    })

    // 3. Display equation
    const eqNode = parsedSameDoc.child(2)
    expect(eqNode.type.name).toBe('docProtected')
    expect(eqNode.attrs).toMatchObject({
      docxIndex: 4,
      formulaDisplay: { latex: 'E=mc^2', tokens: ['E=mc^2'] },
      genXml: '<w:p><m:oMathPara><m:oMath/></m:oMathPara></w:p>',
    })

    // 4. Embedded chart
    const chartNode = parsedSameDoc.child(3)
    expect(chartNode.type.name).toBe('docProtected')
    expect(chartNode.attrs).toMatchObject({
      docxIndex: 5,
      chartDisplay: { kind: 'bar', title: 'Sales' },
      genChart: { kind: 'bar', title: 'Sales' },
    })

    // 5. Table with formatting (identity docxIndex stripped so pasted table saves as new)
    const tbl = parsedSameDoc.child(4)
    expect(tbl.type.name).toBe('docTable')
    expect(tbl.attrs).toMatchObject({
      docxIndex: null,
      tblAlign: 'center',
      widthPx: 320,
      colWidthsPct: [40, 60],
      tblFill: 'F2F2F2',
    })
    expect(tbl.child(0).attrs).toMatchObject({
      repeatHeader: true,
      cantSplit: true,
      heightTwips: 480,
    })
    expect(tbl.child(0).child(0).attrs).toMatchObject({ fill: 'D9EAF7', vAlign: 'center' })
    expect(tbl.child(0).child(1).attrs).toMatchObject({ fill: 'D9EAF7', vAlign: 'bottom' })

    // Cross-document paste strips docxIndex and inline image xml so destination save generates fresh XML/embeds
    setClipboardDocSession('session-B')
    const parsedCrossDoc = parseHtmlWithSchema(source, html)
    expect(parsedCrossDoc.child(0).child(1).attrs).toMatchObject({
      dataUrl: TINY_PNG,
      widthPx: 64,
      heightPx: 48,
      xml: '',
    })
    expect(parsedCrossDoc.child(1).attrs.docxIndex).toBeNull()
    expect(parsedCrossDoc.child(1).attrs.genImage).toMatchObject({
      mime: 'image/png',
      widthPx: 240,
      heightPx: 120,
    })
    expect(parsedCrossDoc.child(2).attrs.docxIndex).toBeNull()
    expect(parsedCrossDoc.child(2).attrs.genXml).toBe(
      '<w:p><m:oMathPara><m:oMath/></m:oMathPara></w:p>',
    )

    // Verify cross-doc pasted content survives save planning without dropping images, embeds, or tables
    const savePlan = pmDocToSavePlan(parsedCrossDoc.toJSON() as unknown as PmNode, [])
    expect(savePlan.saveBlocks.some((b) => b.kind === 'image')).toBe(true)
    expect(savePlan.saveBlocks.some((b) => b.kind === 'chart')).toBe(true)
    expect(savePlan.saveBlocks.some((b) => b.kind === 'xml' && b.xml.includes('<w:tbl'))).toBe(true)
    expect(savePlan.saveBlocks.some((b) => b.kind === 'xml' && b.xml.includes('<m:oMathPara'))).toBe(
      true,
    )

    source.destroy()
  })

  it('converts a pasted block image into docInlineImage when pasting inside a table cell', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docTable',
            content: [
              {
                type: 'docTableRow',
                content: [
                  {
                    type: 'docTableCell',
                    content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'Cell' }] }],
                  },
                ],
              },
            ],
          },
        ],
      },
    })

    // Place caret inside the table cell
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(3))),
    )

    const imgBlock = editor.schema.nodes.docProtected.create({
      blockType: 'image',
      imageDataUrl: TINY_PNG,
      imageWidthPx: 120,
      imageHeightPx: 80,
      imageRotDeg: 90,
    })
    const adapted = adaptPastedSliceForTarget(
      new Slice(editor.schema.nodes.doc.create(null, imgBlock).content, 0, 0),
      editor.state,
    )

    const first = adapted.content.firstChild!
    expect(first.type.name).toBe('docParagraph')
    expect(first.firstChild?.type.name).toBe('docInlineImage')
    expect(first.firstChild?.attrs).toMatchObject({
      dataUrl: TINY_PNG,
      widthPx: 120,
      heightPx: 80,
      rotDeg: 90,
    })

    editor.destroy()
  })

  it('extracts positive CSS dimensions from detached <img> nodes instead of storing 0', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    })

    const html = `<div data-doc-protected="image"><img class="doc-protected-img" src="${TINY_PNG}" style="width:180px;height:90px"></div>`
    const parsed = parseHtmlWithSchema(editor, html)
    const imgNode = parsed.child(0)
    expect(imgNode.type.name).toBe('docProtected')
    expect(imgNode.attrs).toMatchObject({
      blockType: 'image',
      imageDataUrl: TINY_PNG,
      imageWidthPx: 180,
      imageHeightPx: 90,
    })

    expect(
      isForeignPasteHtml(`<img src="${TINY_PNG}" width="180" height="90" data-image-meta="{}">`),
    ).toBe(false)

    editor.destroy()
  })

  it('decodes missing dimensions and multiline data URLs so pasted images survive autosave', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    })

    // Multiline base64 with no explicit width/height attributes on <img>
    const multilinePng = TINY_PNG.replace('base64,', 'base64,\n  ')
      .replace('AAAAEAAAABC', 'AAAAEAAAABC\n  ')
      .replace('data:image/png', 'DATA:IMAGE/PNG')
    const blockParsed = parseHtmlWithSchema(editor, `<img src="${multilinePng}">`)
    const imgNode = blockParsed.child(0)
    expect(imgNode.type.name).toBe('docProtected')
    expect(imgNode.attrs.imageWidthPx).toBe(1)
    expect(imgNode.attrs.imageHeightPx).toBe(1)
    expect(imgNode.attrs.genImage).toMatchObject({
      mime: 'image/png',
      widthPx: 1,
      heightPx: 1,
    })

    // Must serialize into a persistable image saveBlock (never dropped on autosave/rebase)
    const savePlan = pmDocToSavePlan(blockParsed.toJSON() as unknown as PmNode, [])
    const imgSave = savePlan.saveBlocks.find((b) => b.kind === 'image')
    expect(imgSave).toBeTruthy()
    expect(imgSave && imgSave.kind === 'image' ? imgSave.image.widthPx : 0).toBe(1)
    expect(imgSave && imgSave.kind === 'image' ? imgSave.image.heightPx : 0).toBe(1)

    // Inline <img> inside a paragraph also decodes dimensions & normalizes data URL
    const inlineParsed = parseHtmlWithSchema(
      editor,
      `<p>Hi <img data-inline-image="1" src="${multilinePng}"></p>`,
    )
    const inlineImg = inlineParsed.child(0).child(1)
    expect(inlineImg.type.name).toBe('docInlineImage')
    expect(inlineImg.attrs.widthPx).toBe(1)
    expect(inlineImg.attrs.heightPx).toBe(1)
    expect(inlineImg.attrs.dataUrl).toBe(TINY_PNG)

    editor.destroy()
  })

  it('cross-doc paste of wp14 inline images in tables/paragraphs embeds media and saves valid XML', async () => {
    setClipboardDocSession('source-doc-session')
    const foreignDrawingXml =
      '<w:drawing><wp:inline wp14:anchorId="05D7DE64" wp14:editId="05D7DE65">' +
      '<wp:extent cx="914400" cy="914400"/><wp:docPr id="4979" name="Picture 4979"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="rId396"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'

    const source = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: [
              {
                type: 'docInlineImage',
                attrs: {
                  dataUrl: TINY_PNG,
                  widthPx: 32,
                  heightPx: 32,
                  xml: foreignDrawingXml,
                },
              },
              { type: 'text', text: ' after' },
            ],
          },
          {
            type: 'docTable',
            content: [
              {
                type: 'docTableRow',
                content: [
                  {
                    type: 'docTableCell',
                    content: [
                      {
                        type: 'docParagraph',
                        content: [
                          {
                            type: 'docInlineImage',
                            attrs: {
                              dataUrl: TINY_PNG,
                              widthPx: 32,
                              heightPx: 32,
                              xml: foreignDrawingXml,
                            },
                          },
                        ],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    })

    const html = serializeRangeToHtml(source)
    source.destroy()

    // Destination blank document has a distinct session id
    setClipboardDocSession('dest-blank-session')
    const blankParsed = await parseDocx(await buildBlankDocx())
    const dest = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    })
    const parsedSlice = parseHtmlWithSchema(dest, html)
    dest.commands.setContent(parsedSlice.toJSON())

    const plan = pmDocToSavePlan(dest.getJSON() as PmNode, blankParsed.blocks)
    const saved = await saveDocx(blankParsed, plan.saveBlocks, { newPictures: plan.newPictures })
    dest.destroy()

    const zip = await JSZip.loadAsync(saved)
    const docXml = await zip.file('word/document.xml')!.async('string')
    const relsXml = await zip.file('word/_rels/document.xml.rels')!.async('string')

    // Must be strict namespace-aware XML with zero parser errors and no stale rId396
    const xmlDoc = new DOMParser().parseFromString(docXml, 'application/xml')
    expect(xmlDoc.querySelector('parsererror')).toBeNull()
    expect(docXml).not.toContain('rId396')
    expect(zip.file(/^word\/media\//).length).toBeGreaterThan(0)
    expect(relsXml).toContain('media/aidocs')
  })
})
