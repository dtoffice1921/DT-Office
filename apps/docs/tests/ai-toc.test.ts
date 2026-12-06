import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { parseDocx, type SectionSettings } from '@dtoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  AI_TOC_TITLE_BOOKMARK,
  AI_TOC_TITLE_TEXT,
  applyTocHeadingSelections,
  auditAndRecoverSequenceContinuity,
  buildCleanTocSectPrXml,
  buildMissingTocStyleUpserts,
  buildSplitSectionsForLeadingToc,
  classifyTocCandidatesWithAi,
  collectDocumentHeadingsOutsideToc,
  extractTocCandidates,
  findAiTocRegion,
  findAnyTocRegion,
  resolveDocTocTypography,
  storedTocSignature,
  tocEntriesSignature,
  writeLeadingAiTocTransaction,
  type TocCandidate,
  type TocPreviewItem,
} from '../src/renderer/ai/ai-toc'
import { extraPresentForPendingBreaks } from '../src/renderer/ai/pending-sections'
import { resolveHf } from '../src/renderer/hf-sections'
import { pageNumbers } from '../src/renderer/pagination-hf'
import { liveSections } from '../src/renderer/pagination-sections'
import { AiTocPreviewModal } from '../src/renderer/components/AiTocPreviewModal'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { TocActionBar } from '../src/renderer/components/TocActionBar'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { exportPdf, printDoc, type FileActionContext } from '../src/renderer/file-actions'
import { LocaleProvider, setModuleLang, t } from '../src/renderer/i18n/locale'
import { ribbonProps } from './helpers/ribbon-props'

const liveEditors: Editor[] = []
const roots: Array<{ root: Root; el: HTMLElement }> = []

afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
  for (const entry of roots.splice(0)) {
    act(() => entry.root.unmount())
    entry.el.remove()
  }
  setModuleLang('zh')
  vi.restoreAllMocks()
})

const A4_SECTION: SectionSettings = {
  pageWidth: 11906,
  pageHeight: 16838,
  marginTop: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  marginRight: 1440,
  orientation: 'portrait',
  pageBorder: false,
  columns: 1,
}

async function openTestDoc(bodyXml: string, extraStylesXml = '') {
  const bytes = await buildDocx({ bodyXml, extraStylesXml })
  const parsed = await parseDocx(bytes)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  liveEditors.push(editor)
  return { parsed, editor }
}

const ERR_MESSAGES = {
  unavailable: 'AI unavailable',
  emptyResponse: 'Empty response',
  invalidResponse: 'Invalid response',
}

describe('AI end-of-document TOC pipeline', () => {
  it('extracts only compact candidate lines, skips long prose, and preserves redaction markers', async () => {
    const longProse =
      'Đây là một đoạn văn rất dài mô tả chi tiết phương pháp thực nghiệm, bảng số liệu, ' +
      'quy trình kiểm định, kết quả đo lường và thảo luận sâu về các yếu tố ảnh hưởng trong toàn bộ báo cáo nghiên cứu khoa học kéo dài nhiều trang liên tiếp. ' +
      'Nội dung này tuyệt đối không phải là tiêu đề mục lục và cũng không nên được gửi toàn văn cho mô hình AI khi chỉ phân loại tiêu đề.'
    const { parsed, editor } = await openTestDoc(
      `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>1. Giới thiệu chung</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>${longProse}</w:t></w:r></w:p>` +
        `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>1.1 Mục tiêu nghiên cứu</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Đoạn kết cuối tài liệu vẫn giữ nguyên.</w:t></w:r></w:p>`,
    )

    // Withhold "chung" inside paragraph 1 using the redaction mark
    const p1Text = editor.state.doc.child(0).textContent
    const idx = p1Text.indexOf('chung')
    editor
      .chain()
      .setTextSelection({ from: 1 + idx, to: 1 + idx + 'chung'.length })
      .setMark('redaction', { label: 'secret' })
      .run()

    const candidates = extractTocCandidates(
      editor,
      parsed.styles,
      parsed.docDefaults,
      parsed.blocks,
    )
    expect(candidates.some((c) => c.text.includes('1.1 Mục tiêu nghiên cứu'))).toBe(true)
    expect(candidates.some((c) => c.text.includes(longProse.slice(0, 40)))).toBe(false)
    const first = candidates.find((c) => c.text.includes('Giới thiệu'))
    expect(first?.modelText).not.toContain('chung')
    expect(first?.modelText).toContain('{{secret}}')
  })

  it('sends only candidate descriptors to window.desktop.aiChat and parses AI levels', async () => {
    const getAiSettings = vi.fn().mockResolvedValue({ provider: 'openai' })
    const aiChat = vi.fn().mockResolvedValue({
      ok: true,
      content: '[{"id":1,"level":1}]',
    })
    ;(window as unknown as { desktop: unknown }).desktop = { getAiSettings, aiChat }

    const candidates: TocCandidate[] = [
      {
        id: 1,
        pos: 0,
        nodeType: 'docParagraph',
        text: 'Chương 1. Tổng quan',
        modelText: 'Chương 1. Tổng quan',
        existingLevel: null,
        bold: true,
        fontSizePt: 14,
        align: null,
        caps: false,
        isList: false,
        keepNext: true,
      },
      {
        id: 2,
        pos: 24,
        nodeType: 'docParagraph',
        text: 'Lời cảm ơn ngắn',
        modelText: 'Lời cảm ơn ngắn',
        existingLevel: null,
        bold: false,
        fontSizePt: 12,
        align: null,
        caps: false,
        isList: false,
        keepNext: false,
      },
    ]

    const result = await classifyTocCandidatesWithAi(candidates, ERR_MESSAGES)
    expect(getAiSettings).toHaveBeenCalledTimes(1)
    expect(aiChat).toHaveBeenCalledTimes(1)
    const call = aiChat.mock.calls[0][0]
    expect(call.user).toContain('Chương 1. Tổng quan')
    expect(result).toEqual({ ok: true, items: [{ id: 1, level: 1 }] })
  })

  it('returns clear errors when AI is unavailable or returns invalid JSON', async () => {
    ;(window as unknown as { desktop: unknown }).desktop = {
      getAiSettings: vi.fn().mockResolvedValue({}),
      aiChat: vi.fn().mockResolvedValue({ ok: false, error: 'Missing API key' }),
    }
    const sample: TocCandidate[] = [
      {
        id: 1,
        pos: 0,
        nodeType: 'docParagraph',
        text: 'Chapter 1',
        modelText: 'Chapter 1',
        existingLevel: null,
        bold: true,
        fontSizePt: 14,
        align: null,
        caps: false,
        isList: false,
        keepNext: false,
      },
    ]
    await expect(classifyTocCandidatesWithAi(sample, ERR_MESSAGES)).resolves.toEqual({
      ok: false,
      error: 'Missing API key',
    })

    ;(window as unknown as { desktop: unknown }).desktop = {
      getAiSettings: vi.fn().mockResolvedValue({}),
      aiChat: vi.fn().mockResolvedValue({ ok: true, content: 'not json at all' }),
    }
    await expect(classifyTocCandidatesWithAi(sample, ERR_MESSAGES)).resolves.toEqual({
      ok: false,
      error: ERR_MESSAGES.invalidResponse,
    })
  })

  it('preserves existing heading styles and marks unstyled/NormalWeb paragraphs with outlineOnly without mutating formatting', async () => {
    const headingStyles =
      `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:jc w:val="center"/><w:outlineLvl w:val="1"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="NormalWeb"><w:name w:val="Normal (Web)"/></w:style>`
    const { parsed, editor } = await openTestDoc(
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Chương 1</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="NormalWeb"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>* Bước 1</w:t></w:r><w:r><w:t>: Chuẩn bị</w:t></w:r></w:p>`,
      headingStyles,
    )
    const styles = parsed.styles
    const p1Pos = 0
    const p2Pos = editor.state.doc.child(0).nodeSize

    const tr = editor.state.tr
    const changed = applyTocHeadingSelections(
      tr,
      editor.state.schema,
      [
        { pos: p1Pos, checked: true, level: 1 },
        { pos: p2Pos, checked: true, level: 2 },
      ],
      styles,
    )
    expect(changed).toBe(1)
    editor.view.dispatch(tr)

    const h1 = editor.state.doc.child(0)
    const h2 = editor.state.doc.child(1)
    expect(h1.type.name).toBe('docHeading')
    expect(h1.attrs.styleId).toBe('Heading1')
    expect(h1.attrs.outlineOnly).toBeNull()
    expect(h1.textContent).toBe('Chương 1')

    // NormalWeb paragraph keeps its original styleId and left alignment via outlineOnly=true
    expect(h2.type.name).toBe('docHeading')
    expect(h2.attrs.level).toBe(2)
    expect(h2.attrs.styleId).toBe('NormalWeb')
    expect(h2.attrs.outlineOnly).toBe(true)
    expect(h2.attrs.align).toBe('left')
    expect(h2.textContent).toBe('* Bước 1: Chuẩn bị')
  })

  it('inherits font family, size, color, and line spacing from current document styles', async () => {
    const customNormal =
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>` +
      `<w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>` +
      `<w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="26"/><w:color w:val="223344"/></w:rPr></w:style>`
    const { parsed, editor } = await openTestDoc(
      `<w:p><w:r><w:t>Body paragraph</w:t></w:r></w:p>`,
      customNormal,
    )

    const typo = resolveDocTocTypography(editor.state.doc, parsed, A4_SECTION)
    expect(typo.fontFamily).toBe('Times New Roman')
    expect(typo.sizeHalfPoints).toBe(26)
    expect(typo.color).toBe('223344')
    expect(typo.lineRawTwips).toBe(360)
    expect(typo.lineRule).toBe('auto')
  })

  it('inserts "MỤC LỤC" + flat Level-1 TOC + Section break at document start without losing content or duplicating on update', async () => {
    const { parsed, editor } = await openTestDoc(
      `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Chương 1. Đặt vấn đề</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>1.1 Bối cảnh nghiên cứu</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Nội dung cuối bài viết cần bảo toàn.</w:t></w:r></w:p>`,
    )
    const styles = parsed.styles
    const typography = resolveDocTocTypography(editor.state.doc, parsed, A4_SECTION)
    const cleanSectPr = buildCleanTocSectPrXml(
      '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/><w:pgNumType w:start="3"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
      A4_SECTION,
    )
    expect(cleanSectPr).not.toContain('headerReference')
    expect(cleanSectPr).not.toContain('footerReference')
    expect(cleanSectPr).not.toContain('pgNumType')
    expect(cleanSectPr).not.toContain('titlePg')

    const tr1 = editor.state.tr
    const r1 = writeLeadingAiTocTransaction(
      tr1,
      editor.state.schema,
      ['1', '2'],
      typography,
      'TOC line',
      styles,
      parsed.blocks,
      { cleanTocSectPrXml: cleanSectPr, flatLevel1: true },
    )
    expect(r1).toEqual({ inserted: true, updated: false, entryCount: 2, maxLevel: 1 })
    editor.view.dispatch(tr1)

    // Leading section: [Title "MỤC LỤC", tocLine1, tocLine2, Section break] before body content
    const titleNode = editor.state.doc.child(0)
    expect(titleNode.textContent).toBe(AI_TOC_TITLE_TEXT)
    expect(titleNode.attrs.hiddenBookmarks).toContain(AI_TOC_TITLE_BOOKMARK)

    const tocLine1 = editor.state.doc.child(1)
    const tocLine2 = editor.state.doc.child(2)
    const sectBreakNode = editor.state.doc.child(3)
    expect(tocLine1.attrs.fieldDisplay?.level).toBe(1)
    expect(tocLine2.attrs.fieldDisplay?.level).toBe(1)
    expect(tocLine2.attrs.fieldDisplay?.indentLeftTwips).toBe(0)
    expect(tocLine1.attrs.genXml).toContain('<w:hyperlink w:anchor="_TocDto1"')
    expect(tocLine2.attrs.genXml).toContain('<w:pStyle w:val="TOC1"/>')
    expect(tocLine2.attrs.genXml).toContain('<w:ind w:left="0" w:hanging="0" w:firstLine="0"/>')
    expect(tocLine1.attrs.genXml).toContain(' TOC \\o "1-2" \\h \\z \\u ')
    expect(sectBreakNode.attrs.label).toBe('Section break paragraph')
    expect(sectBreakNode.attrs.genXml).toContain('<w:sectPr')
    expect(editor.state.doc.child(4).textContent).toBe('Chương 1. Đặt vấn đề')
    expect(editor.state.doc.child(6).textContent).toBe('Nội dung cuối bài viết cần bảo toàn.')

    // Compute format state while TOC title or TOC line is selected -> tocSelected must be true
    editor.commands.setTextSelection(1)
    expect(computeFormatState(editor).tocSelected).toBe(true)

    const tocPos = editor.state.doc.child(0).nodeSize
    editor.commands.setNodeSelection(tocPos)
    expect(computeFormatState(editor).tocSelected).toBe(true)

    // Updating the existing AI TOC replaces it cleanly at start without duplicating Section break
    const tr2 = editor.state.tr
    const r2 = writeLeadingAiTocTransaction(
      tr2,
      editor.state.schema,
      ['1', '3'],
      typography,
      'TOC line',
      styles,
      parsed.blocks,
    )
    expect(r2).toEqual({ inserted: false, updated: true, entryCount: 2, maxLevel: 1 })
    editor.view.dispatch(tr2)

    const region = findAiTocRegion(editor.state.doc, parsed.blocks)
    expect(region?.hasTrailingSectionBreak).toBe(true)
    expect(region?.from).toBe(0)
    expect(findAnyTocRegion(editor.state.doc, parsed.blocks)?.isAiToc).toBe(true)
    expect(editor.state.doc.childCount).toBe(7)
    expect(storedTocSignature(editor.state.doc)).toBe(
      '1:Chương 1. Đặt vấn đề:1\n1:1.1 Bối cảnh nghiên cứu:3',
    )

    const headingsOutside = collectDocumentHeadingsOutsideToc(
      editor.state.doc,
      styles,
      parsed.blocks,
      { excludeAppendixSubheadings: true },
    )
    expect(headingsOutside).toHaveLength(2)
    expect(tocEntriesSignature(headingsOutside, ['1', '3'], { flatLevel1: true })).toBe(
      storedTocSignature(editor.state.doc),
    )

    // Save plan carries refreshed page number 3 + missing TOC1 style upsert + clean leading sectPr
    const upserts = buildMissingTocStyleUpserts(r2.maxLevel, typography, styles, {
      flatLevel1: true,
    })
    expect(upserts.TOC1).toBeDefined()
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const tocSaveXml = plan.saveBlocks
      .filter(
        (b): b is { kind: 'xml'; xml: string } =>
          b.kind === 'xml' &&
          (b.xml.includes('TOC \\o "1-2"') || b.xml.includes('PAGEREF _TocDto')),
      )
      .map((b) => b.xml)
      .join('\n')
    expect(tocSaveXml).toContain('TOC \\o "1-2"')
    expect(tocSaveXml).toMatch(/<w:t[^>]*>1<\/w:t>/)
    expect(tocSaveXml).toMatch(/<w:t[^>]*>3<\/w:t>/)
  })

  it('splits into clean TOC Section 0 (no H/F/page numbers) + Body Section 1 (starts at page 1, keeps H/F & layout)', async () => {
    const { parsed, editor } = await openTestDoc(
      `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Chương 1. Đặt vấn đề</w:t></w:r></w:p>`,
    )
    const typo = resolveDocTocTypography(editor.state.doc, parsed, A4_SECTION)
    const cleanSectPr = buildCleanTocSectPrXml(undefined, A4_SECTION)
    const tr = editor.state.tr
    writeLeadingAiTocTransaction(
      tr,
      editor.state.schema,
      ['1'],
      typo,
      'TOC line',
      parsed.styles,
      parsed.blocks,
      { cleanTocSectPrXml: cleanSectPr, flatLevel1: true },
    )
    editor.view.dispatch(tr)

    const bodyOrigSection = {
      firstBlockIndex: 0,
      lastBlockIndex: Math.max(parsed.blocks.length - 1, 0),
      startType: 'continuous' as const,
      settings: A4_SECTION,
      titlePg: false,
      headerRefs: {},
      footerRefs: {},
      sectPrXml: '<w:sectPr/>',
    }
    const bodyFooter = { text: 'Research Footer', pageNumber: true }
    const split = buildSplitSectionsForLeadingToc({
      sections: [bodyOrigSection],
      fallbackSection: A4_SECTION,
      titlePg: false,
      header: { text: 'Journal Header' },
      footer: bodyFooter,
      hfVariants: {
        headerFirst: null,
        footerFirst: null,
        headerEven: null,
        footerEven: null,
      },
      sectionHfEdits: {},
      hfLinks: {},
      sectionsDirty: [],
      pgNumDirtySections: [],
      trailingStartType: null,
      pgNumEdit: null,
      hasExistingLeadingSectionBreak: false,
      cleanTocSectPrXml: cleanSectPr,
    })

    expect(split.changed).toBe(true)
    expect(split.nextSections).toHaveLength(2)
    expect(split.nextSections[0]).toMatchObject({
      pendingBreak: true,
      lastBlockIndex: -1,
      headerRefs: {},
      footerRefs: {},
      titlePg: false,
    })
    expect(split.nextSections[1]).toMatchObject({
      startType: 'nextPage',
      pageNumberStart: 1,
    })
    expect(split.nextTrailingStartType).toBe('nextPage')
    expect(split.nextPgNumEdit).toEqual({ fmt: undefined, start: 1 })

    // Pending break preservation keeps both sections active in liveSections
    const extra = extraPresentForPendingBreaks(editor.state.doc, split.nextSections)
    expect(liveSections(split.nextSections, [{ docxIndex: 0 } as never], extra)).toHaveLength(2)

    // Header/Footer resolution: TOC Section 0 has NO header/footer/page numbers; Body Section 1 preserves them
    const hfState = {
      sections: split.nextSections,
      edits: split.nextSectionHfEdits,
      links: split.nextHfLinks,
      docStrips: {
        header: { text: 'Journal Header' },
        footer: bodyFooter,
        variants: { headerFirst: null, footerFirst: null, headerEven: null, footerEven: null },
      },
      parsed: parsed,
    }
    expect(resolveHf(hfState, 0, 'header', 'default').value).toBeNull()
    expect(resolveHf(hfState, 0, 'footer', 'default').value).toBeNull()
    expect(resolveHf(hfState, 1, 'header', 'default').value?.text).toBe('Journal Header')
    expect(resolveHf(hfState, 1, 'footer', 'default').value?.pageNumber).toBe(true)

    // Page numbering: even if TOC takes 2 pages, Body Section 1 independently starts at page 1
    const nums = pageNumbers(
      [
        { section: 0 } as never,
        { section: 0 } as never,
        { section: 1 } as never,
        { section: 1 } as never,
      ],
      split.nextSections,
    )
    expect(nums).toEqual([1, 2, 1, 2])
  })

  it('includes 1 entry per Appendix header and excludes subheadings inside appendices', async () => {
    const { parsed, editor } = await openTestDoc(
      `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>I. Kết luận</w:t></w:r></w:p>` +
        `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>PHỤ LỤC</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Phụ lục 1: Phiếu khảo sát</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>1. Thông tin chung</w:t></w:r></w:p>` +
        `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>I. Câu hỏi chuyên sâu</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Phụ lục 2. Số liệu phỏng vấn</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>Mục con trong phụ lục 2</w:t></w:r></w:p>`,
    )

    const candidates = extractTocCandidates(
      editor,
      parsed.styles,
      parsed.docDefaults,
      parsed.blocks,
    )
    expect(candidates.map((c) => c.text)).toEqual([
      'I. Kết luận',
      'Phụ lục 1: Phiếu khảo sát',
      'Phụ lục 2. Số liệu phỏng vấn',
    ])

    const headings = collectDocumentHeadingsOutsideToc(
      editor.state.doc,
      parsed.styles,
      parsed.blocks,
      { excludeAppendixSubheadings: true },
    )
    expect(headings.map((h) => h.text)).toEqual([
      'I. Kết luận',
      'Phụ lục 1: Phiếu khảo sát',
      'Phụ lục 2. Số liệu phỏng vấn',
    ])
  })

  it('audits numbering continuity: recovers existing missing head items and flags truly absent numbers without fabricating', async () => {
    const { parsed, editor } = await openTestDoc(
      // I. Mở đầu is plain unformatted text (AI missed it) before II. Phương pháp
      `<w:p><w:r><w:t>I. Đặt vấn đề ban đầu cho nghiên cứu</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>II. Quy trình thực hiện</w:t></w:r></w:p>` +
        // 1.1 is truly absent before 1.2; Bước 1 and Bước 2 exist in doc even if missed by AI
        `<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>1.2 Phân tích dữ liệu</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Bước 1: Chuẩn bị mẫu</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Bước 2: Kiểm tra thiết bị</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>Bước 3: Tiến hành đo</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>Bước 4: Ghi chép kết quả</w:t></w:r></w:p>`,
    )

    const candidates = extractTocCandidates(
      editor,
      parsed.styles,
      parsed.docDefaults,
      parsed.blocks,
    )
    // Simulate AI only picking II., 1.2, Bước 3, Bước 4 (missing I., Bước 1, Bước 2)
    const initialItems: TocPreviewItem[] = candidates.map((c) => ({
      id: c.id,
      pos: c.pos,
      text: c.text,
      level: c.existingLevel ?? 1,
      checked: c.existingLevel !== null,
      existingLevel: c.existingLevel,
      pageText: '',
    }))

    const audited = auditAndRecoverSequenceContinuity(
      editor.state.doc,
      initialItems,
      candidates,
      parsed.styles,
      parsed.docDefaults,
      parsed.blocks,
    )

    const checked = audited.items.filter((it) => it.checked)
    expect(checked.map((it) => it.text)).toEqual([
      'I. Đặt vấn đề ban đầu cho nghiên cứu',
      'II. Quy trình thực hiện',
      '1.2 Phân tích dữ liệu',
      'Bước 1: Chuẩn bị mẫu',
      'Bước 2: Kiểm tra thiết bị',
      'Bước 3: Tiến hành đo',
      'Bước 4: Ghi chép kết quả',
    ])
    expect(checked[0].recovered).toBe(true)
    expect(checked[3].recovered).toBe(true)
    expect(checked[4].recovered).toBe(true)

    // 1.1 does not exist anywhere in the document -> flagged cleanly in gaps, never fabricated
    expect(audited.gaps).toHaveLength(1)
    expect(audited.gaps[0].missingLabels).toEqual(['1.1'])
    expect(audited.gaps[0].beforeText).toBe('1.2 Phân tích dữ liệu')
  })

  it('batches > 100 candidates so late sections and appendices are always classified', async () => {
    const getAiSettings = vi.fn().mockResolvedValue({ provider: 'openai' })
    const aiChat = vi.fn().mockImplementation(async ({ user }: { user: string }) => {
      const jsonStart = user.indexOf('[')
      const arr = JSON.parse(user.slice(jsonStart)) as Array<{ id: number }>
      return {
        ok: true,
        content: JSON.stringify(
          arr
            .filter((item) => item.id === 1 || item.id === 150)
            .map((it) => ({ id: it.id, level: 1 })),
        ),
      }
    })
    ;(window as unknown as { desktop: unknown }).desktop = { getAiSettings, aiChat }

    const manyCandidates: TocCandidate[] = Array.from({ length: 150 }, (_, idx) => ({
      id: idx + 1,
      pos: idx * 20,
      nodeType: 'docParagraph',
      text: `Mục ${idx + 1}`,
      modelText: `Mục ${idx + 1}`,
      existingLevel: null,
      bold: true,
      fontSizePt: 13,
      align: null,
      caps: false,
      isList: false,
      keepNext: false,
    }))

    const res = await classifyTocCandidatesWithAi(manyCandidates, ERR_MESSAGES)
    expect(aiChat).toHaveBeenCalledTimes(2)
    expect(res).toEqual({
      ok: true,
      items: [
        { id: 1, level: 1 },
        { id: 150, level: 1 },
      ],
    })
  })
})

describe('AI TOC UI & pre-print/PDF refresh hooks', () => {
  it('renders References -> AI TOC button & triggers handler', async () => {
    const { editor } = await openTestDoc(`<w:p><w:r><w:t>Test</w:t></w:r></w:p>`)
    const onCreateAiToc = vi.fn()
    ;(window as unknown as { desktop: unknown }).desktop = { onLanguageChanged: () => () => {} }
    setModuleLang('vi')

    const el = document.createElement('div')
    document.body.appendChild(el)
    const root = createRoot(el)
    roots.push({ root, el })

    act(() => {
      root.render(
        createElement(LocaleProvider, {
          initial: 'vi',
          children: createElement(Ribbon, {
            ...ribbonProps(editor, computeFormatState(editor)),
            tabRequest: { tab: 'references', nonce: 1 },
            onCreateAiToc,
          }),
        }),
      )
    })

    const btn = Array.from(el.querySelectorAll('button')).find((b) =>
      b.textContent?.includes(t('ribbonAiTocEnd')),
    )
    expect(btn).toBeDefined()
    act(() => btn!.click())
    expect(onCreateAiToc).toHaveBeenCalledTimes(1)
  })

  it('renders AiTocPreviewModal items and lets users toggle, change level, and confirm', () => {
    ;(window as unknown as { desktop: unknown }).desktop = { onLanguageChanged: () => () => {} }
    setModuleLang('vi')
    const el = document.createElement('div')
    document.body.appendChild(el)
    const root = createRoot(el)
    roots.push({ root, el })

    const onToggleItem = vi.fn()
    const onChangeLevel = vi.fn()
    const onConfirm = vi.fn()

    act(() => {
      root.render(
        createElement(LocaleProvider, {
          initial: 'vi',
          children: createElement(AiTocPreviewModal, {
            loading: false,
            error: null,
            items: [
              {
                id: 0,
                pos: 0,
                text: 'Chương 1. Mở đầu',
                level: 1,
                checked: true,
                existingLevel: null,
                pageText: '2',
                recovered: true,
              },
            ],
            sequenceGaps: [
              {
                id: 'lead:roman:0',
                kind: 'leading',
                missingLabels: ['I'],
                beforePos: 0,
                beforeText: 'II. Phương pháp',
              },
            ],
            isUpdatingExisting: false,
            hasExistingStyledHeadings: false,
            onToggleItem,
            onChangeLevel,
            onRetryAi: vi.fn(),
            onUseExistingHeadings: vi.fn(),
            onConfirm,
            onClose: vi.fn(),
          }),
        }),
      )
    })

    expect(el.querySelector('.ai-toc-flat-note')).not.toBeNull()
    expect(el.querySelector('.ai-toc-gap-box')?.textContent).toContain('I')
    expect(el.querySelector('.ai-toc-badge-recovered')?.textContent).toContain(
      t('ribbonAiTocRecoveredBadge'),
    )
    expect(el.querySelector('.ai-toc-compare-box')?.textContent).toContain(
      t('ribbonAiTocCompareRecovered', { found: 1, recovered: 1, missing: 1 }),
    )

    const checkbox = el.querySelector<HTMLInputElement>('input[type="checkbox"]')!
    const select = el.querySelector<HTMLSelectElement>('select')!
    const confirmBtn = el.querySelector<HTMLButtonElement>('button.btn-primary')!

    act(() => checkbox.click())
    act(() => {
      select.value = '2'
      select.dispatchEvent(new Event('change', { bubbles: true }))
    })
    act(() => confirmBtn.click())

    expect(onToggleItem).toHaveBeenCalledWith(0)
    expect(onChangeLevel).toHaveBeenCalledWith(0, 2)
    expect(onConfirm).toHaveBeenCalledTimes(1)
  })

  it('renders TocActionBar "Cập nhật mục lục" when TOC is selected and marks stale', async () => {
    const { parsed, editor } = await openTestDoc(
      `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Chương 1</w:t></w:r></w:p>`,
    )
    const typo = resolveDocTocTypography(editor.state.doc, parsed, A4_SECTION)
    const tr = editor.state.tr
    writeLeadingAiTocTransaction(
      tr,
      editor.state.schema,
      ['1'],
      typo,
      'TOC line',
      parsed.styles,
      parsed.blocks,
      { cleanTocSectPrXml: buildCleanTocSectPrXml(undefined, A4_SECTION), flatLevel1: true },
    )
    editor.view.dispatch(tr)

    const tocPos = editor.state.doc.child(0).nodeSize
    editor.commands.setNodeSelection(tocPos)
    const lineDom = editor.view.dom.querySelector('.doc-toc-line') as HTMLElement | null
    expect(lineDom).not.toBeNull()
    lineDom!.getBoundingClientRect = () =>
      ({ left: 80, top: 140, bottom: 160, width: 320, height: 20 }) as DOMRect

    ;(window as unknown as { desktop: unknown }).desktop = { onLanguageChanged: () => () => {} }
    setModuleLang('vi')
    const el = document.createElement('div')
    document.body.appendChild(el)
    const root = createRoot(el)
    roots.push({ root, el })

    const onUpdateToc = vi.fn()
    act(() => {
      root.render(
        createElement(LocaleProvider, {
          initial: 'vi',
          children: createElement(TocActionBar, {
            editor,
            visible: true,
            needsUpdate: true,
            onUpdateToc,
          }),
        }),
      )
    })

    const updateBtn = el.querySelector<HTMLButtonElement>('.toc-action-bar-btn')
    expect(updateBtn).not.toBeNull()
    expect(updateBtn!.textContent).toContain(t('ribbonTocUpdateButton'))
    expect(el.querySelector('.toc-action-bar-badge')?.textContent).toContain(
      t('ribbonTocNeedsUpdate'),
    )
    act(() => updateBtn!.click())
    expect(onUpdateToc).toHaveBeenCalledTimes(1)
  })

  it('extracts & recovers NormalWeb bulleted * Bước 1/2, II., 3., 3.1–3.3, table headings, and ignores existing TOC', async () => {
    const stylesXml =
      `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="NormalWeb"><w:name w:val="Normal (Web)"/></w:style>` +
      `<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style>`
    const { parsed, editor } = await openTestDoc(
      // Existing manual TOC at start that must be skipped during candidate extraction
      `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>MỤC LỤC</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t>Mục cũ trong TOC</w:t><w:tab/><w:t>1</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t>Mục cũ khác</w:t><w:tab/><w:t>2</w:t></w:r></w:p>` +
        // Missing I before II; II..III, 3., 3.1-3.3, * Bước 1/2 NormalWeb vs * Bước 3-5 Heading2
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>II. Sơ lược đặc điểm tình hình đơn vị</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>III. Mục đích yêu cầu</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>1. Thực trạng ban đầu</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>2. Sự cần thiết</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>3. Nội dung sáng kiến</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>3.1. Tiến trình thực hiện</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>3.2. Thời gian thực hiện</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>3.3. Biện pháp thực hiện</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="NormalWeb"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>* Bước 1</w:t></w:r><w:r><w:t>: Chuẩn bị</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="NormalWeb"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>* Bước 2</w:t></w:r><w:r><w:t>: Tiến trình thực hiện:</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Bước 1: Chuẩn bị linh kiện minh họa trong danh sách</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Bước 2: Thiết kế mạch điện minh họa trong danh sách</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>* Bước 3</w:t></w:r><w:r><w:t>: Chấm chọn sản phẩm cấp trường</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>* Bước 4</w:t></w:r><w:r><w:t>: Đăng ký các sản phẩm dự thi cấp Tỉnh</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">* Bước 5: </w:t></w:r><w:r><w:t>Hoàn thiện sản phẩm dự thi gởi về Tỉnh</w:t></w:r></w:p>` +
        `<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>IV. Bảng tổng hợp hiệu quả</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Phụ lục 1</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Mục con trong phụ lục bị loại</w:t></w:r></w:p>`,
      stylesXml,
    )

    const cands = extractTocCandidates(editor, parsed.styles, parsed.docDefaults, parsed.blocks)
    const texts = cands.map((c) => c.text)
    expect(texts).not.toContain('Mục cũ trong TOC\t1')
    expect(texts).not.toContain('MỤC LỤC')
    expect(texts).toContain('* Bước 1: Chuẩn bị')
    expect(texts).toContain('* Bước 2: Tiến trình thực hiện:')
    expect(texts).toContain('IV. Bảng tổng hợp hiệu quả')
    expect(texts).not.toContain('Mục con trong phụ lục bị loại')

    const b1Cand = cands.find((c) => c.text === '* Bước 1: Chuẩn bị')!
    expect(b1Cand.leadingBold).toBe(true)
    expect(b1Cand.hasBulletPrefix).toBe(true)
    const tblCand = cands.find((c) => c.text === 'IV. Bảng tổng hợp hiệu quả')!
    expect(tblCand.inTable).toBe(true)

    // Simulate AI missing "3. Nội dung sáng kiến", "* Bước 1", and "* Bước 2"
    // while returning other styled headings + table heading
    const aiPickedIds = new Set(
      cands
        .filter(
          (c) =>
            (c.existingLevel !== null && !c.text.startsWith('3. Nội dung')) ||
            c.text === 'IV. Bảng tổng hợp hiệu quả',
        )
        .map((c) => c.id),
    )
    const initialItems: TocPreviewItem[] = cands.map((c) => ({
      id: c.id,
      pos: c.pos,
      text: c.text,
      level: c.existingLevel ?? 1,
      checked: aiPickedIds.has(c.id),
      existingLevel: c.existingLevel,
      pageText: '',
      ...(c.isAppendixHeader ? { isAppendixHeader: true } : {}),
    }))

    const audited = auditAndRecoverSequenceContinuity(
      editor.state.doc,
      initialItems,
      cands,
      parsed.styles,
      parsed.docDefaults,
      parsed.blocks,
    )
    const checkedTexts = audited.items.filter((it) => it.checked).map((it) => it.text)
    expect(checkedTexts).toEqual([
      'II. Sơ lược đặc điểm tình hình đơn vị',
      'III. Mục đích yêu cầu',
      '1. Thực trạng ban đầu',
      '2. Sự cần thiết',
      '3. Nội dung sáng kiến',
      '3.1. Tiến trình thực hiện',
      '3.2. Thời gian thực hiện',
      '3.3. Biện pháp thực hiện',
      '* Bước 1: Chuẩn bị',
      '* Bước 2: Tiến trình thực hiện:',
      '* Bước 3: Chấm chọn sản phẩm cấp trường',
      '* Bước 4: Đăng ký các sản phẩm dự thi cấp Tỉnh',
      '* Bước 5: Hoàn thiện sản phẩm dự thi gởi về Tỉnh',
      'IV. Bảng tổng hợp hiệu quả',
      'Phụ lục 1',
    ])
    // Only genuinely absent leading item "I" before "II." should be warned
    expect(audited.gaps).toHaveLength(1)
    expect(audited.gaps[0].missingLabels).toEqual(['I'])

    // Applying selections preserves table cell schema (outlineLevel on docParagraph) and NormalWeb styling
    const tr = editor.state.tr
    applyTocHeadingSelections(
      tr,
      editor.state.schema,
      audited.items.map((it) => ({ pos: it.pos, checked: it.checked, level: it.level })),
      parsed.styles,
    )
    const headings = collectDocumentHeadingsOutsideToc(tr.doc, parsed.styles, parsed.blocks, {
      excludeAppendixSubheadings: true,
    })
    expect(headings.map((h) => h.text)).toEqual(checkedTexts)
  })

  it('refreshes TOC before printDoc and exportPdf', async () => {
    const refreshTocBeforePrintOrExport = vi.fn(() => false)
    const exportPdfMock = vi.fn().mockResolvedValue({ ok: true, path: '/tmp/out.pdf' })
    ;(window as unknown as { desktop: unknown }).desktop = {
      exportPdf: exportPdfMock,
    }
    const pvPage = document.createElement('div')
    pvPage.className = 'pv-page'
    pvPage.style.width = '794px'
    pvPage.style.height = '1123px'
    document.body.appendChild(pvPage)

    const baseCtx = {
      doc: {
        fileName: 'report.docx',
        filePath: '/tmp/report.docx',
        parsed: { blocks: [] },
      },
      sections: [],
      section: null,
      pendingMixedExportRef: { current: false },
      bumpPendingExportTick: vi.fn(),
      printAutoOpenedPreviewRef: { current: false },
      setShowPrintDialog: vi.fn(),
      setShowPagePreview: vi.fn(),
      setStatus: vi.fn(),
      refreshTocBeforePrintOrExport,
    } as unknown as FileActionContext

    try {
      printDoc(baseCtx)
      expect(refreshTocBeforePrintOrExport).toHaveBeenCalledTimes(1)

      const ok = await exportPdf(baseCtx, '/tmp/out.pdf')
      expect(ok).toBe(true)
      expect(refreshTocBeforePrintOrExport).toHaveBeenCalledTimes(2)
      expect(exportPdfMock).toHaveBeenCalledTimes(1)
    } finally {
      pvPage.remove()
    }
  })
})
