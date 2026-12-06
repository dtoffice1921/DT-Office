import type { Editor } from '@tiptap/core'
import type { Node as PmNode, Schema } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import {
  DEFAULT_SECTION,
  applySectionSettings,
  generateTocFieldXml,
  tocLevelOf,
  type Block,
  type DocDefaults,
  type FieldDisplay,
  type HeaderFooter,
  type ParsedDocFull,
  type SectionInfo,
  type SectionSettings,
  type StyleInfo,
  type StyleUpsert,
  type TocEntry,
  type TocFieldOptions,
} from '@dtoffice/docx-engine'
import { defaultParaDisplay } from '../doc-style-css'
import type { HfVariantsState } from '../doc-state'
import { editKey, type HfKind } from '../hf-sections'
import { collectHeadings, type HeadingRef } from '../editor/headings'
import { defaultParagraphStyleId, type StyleMap } from '../style-gallery'
import { modelTextOf, redactNode, type RedactableNode } from './redact-view'

export const AI_TOC_TITLE_BOOKMARK = '_DtoAiTocTitle'
export const AI_TOC_TITLE_TEXT = 'MỤC LỤC'
export const PAGE_BREAK_PARAGRAPH_XML = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'

const AI_BATCH_SIZE = 100
const MAX_CANDIDATE_TEXT_LEN = 280

export interface TocCandidate {
  id: number
  pos: number
  nodeType: 'docHeading' | 'docParagraph' | 'docListItem'
  /** full display text from the document */
  text: string
  /** redacted text sent to AI (never leaks withheld spans) */
  modelText: string
  /** heading level already present in document, if any */
  existingLevel: number | null
  bold: boolean
  leadingBold?: boolean
  hasBulletPrefix?: boolean
  inTable?: boolean
  styleId?: string | null
  fontSizePt: number | null
  align: string | null
  caps: boolean
  isList: boolean
  keepNext: boolean
  /** true when this line is an appendix header ("Phụ lục 1", etc.) */
  isAppendixHeader?: boolean
}

export interface TocPreviewItem {
  id: number
  pos: number
  text: string
  level: number
  checked: boolean
  existingLevel: number | null
  pageText: string
  /** true when recovered automatically during numbering continuity check */
  recovered?: boolean
  /** true when this item is a top-level Appendix title */
  isAppendixHeader?: boolean
}

export interface TocSequenceGap {
  id: string
  kind: 'leading' | 'between'
  missingLabels: string[]
  beforePos: number
  beforeText: string
  afterPos?: number
  afterText?: string
}

export interface TocRegion {
  from: number
  to: number
  hasTitleParagraph: boolean
  hasLeadingPageBreak?: boolean
  hasTrailingSectionBreak?: boolean
  sectionBreakFrom?: number
  sectionBreakTo?: number
  tocFrom: number
  tocTo: number
  isAiToc: boolean
}

export interface DocTocTypography {
  fontFamily?: string
  eaFontFamily?: string
  sizeHalfPoints?: number
  color?: string
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineRawTwips?: number
  lineSpacing?: number
  contentWidthTwips: number
  tocStyleIds: Partial<Record<number, string>>
  hasTocHeadingStyle: boolean
  tocHeadingStyleId?: string
}

const blocksByDocxIndexCache = new WeakMap<readonly Block[], Map<number, Block>>()

function blockByDocxIndexMap(blocks: readonly Block[]): Map<number, Block> {
  let map = blocksByDocxIndexCache.get(blocks)
  if (!map) {
    map = new Map<number, Block>()
    for (const b of blocks) {
      if (b.docxIndex !== null && !map.has(b.docxIndex)) map.set(b.docxIndex, b)
    }
    blocksByDocxIndexCache.set(blocks, map)
  }
  return map
}

function xmlOfBlock(node: PmNode, blocks?: readonly Block[]): string {
  if (node.attrs?.genXml) return String(node.attrs.genXml)
  const idx = node.attrs?.docxIndex
  if (idx === null || idx === undefined || !blocks) return ''
  return blockByDocxIndexMap(blocks).get(Number(idx))?.originalXml ?? ''
}

function isTocLineNode(node: PmNode): boolean {
  if (node.type.name !== 'docProtected') return false
  const fd = node.attrs?.fieldDisplay as FieldDisplay | null | undefined
  return fd?.kind === 'tocLine'
}

function isPageBreakNode(node: PmNode | undefined | null): boolean {
  if (!node || node.type.name !== 'docProtected') return false
  const fd = node.attrs?.fieldDisplay as FieldDisplay | null | undefined
  return fd?.kind === 'pageBreak'
}

function isAiTocTitleNode(node: PmNode): boolean {
  if (node.type.name !== 'docParagraph' && node.type.name !== 'docHeading') return false
  const hidden = node.attrs?.hiddenBookmarks as string[] | null | undefined
  return Array.isArray(hidden) && hidden.includes(AI_TOC_TITLE_BOOKMARK)
}

function isSectionBreakNode(node: PmNode | undefined | null, blocks?: readonly Block[]): boolean {
  if (!node || node.type.name !== 'docProtected') return false
  const label = node.attrs?.label
  if (label === 'Section break paragraph') return true
  const xml = xmlOfBlock(node, blocks)
  return xml.includes('<w:sectPr')
}

/**
 * Locate the TOC region created by the AI TOC feature, tracking whether a
 * leading page break (legacy) or trailing section break accompanies it.
 */
export function findAiTocRegion(doc: PmNode, blocks?: readonly Block[]): TocRegion | null {
  const top: Array<{ node: PmNode; from: number; to: number }> = []
  doc.forEach((node, offset) => {
    top.push({ node, from: offset, to: offset + node.nodeSize })
  })
  for (let i = 0; i < top.length; i++) {
    if (!isAiTocTitleNode(top[i].node)) continue
    const hasLeadingPageBreak = i > 0 && isPageBreakNode(top[i - 1].node)
    const from = hasLeadingPageBreak ? top[i - 1].from : top[i].from
    let tocFrom = top[i].to
    let tocTo = top[i].to
    let j = i + 1
    while (j < top.length && isTocLineNode(top[j].node)) {
      if (j === i + 1) tocFrom = top[j].from
      tocTo = top[j].to
      j++
    }
    if (tocTo === top[i].to && j < top.length && top[j].node.type.name === 'docProtected') {
      const firstXml = xmlOfBlock(top[j].node, blocks)
      if (/<w:instrText[^>]*>\s*TOC[\s\\]/.test(firstXml)) {
        tocFrom = top[j].from
        let depth = 0
        while (j < top.length) {
          const xml = xmlOfBlock(top[j].node, blocks)
          depth += (xml.match(/w:fldCharType="begin"/g) ?? []).length
          depth -= (xml.match(/w:fldCharType="end"/g) ?? []).length
          tocTo = top[j].to
          j++
          if (depth <= 0) break
        }
      }
    }
    const nextNode = j < top.length ? top[j] : undefined
    const hasTrailingSectionBreak = isSectionBreakNode(nextNode?.node, blocks)
    return {
      from,
      to: tocTo,
      hasTitleParagraph: true,
      hasLeadingPageBreak,
      hasTrailingSectionBreak,
      ...(hasTrailingSectionBreak && nextNode
        ? { sectionBreakFrom: nextNode.from, sectionBreakTo: nextNode.to }
        : {}),
      tocFrom,
      tocTo,
      isAiToc: true,
    }
  }
  return null
}

/**
 * Locate either the AI end-of-document TOC or any existing TOC field region in the document.
 */
export function findAnyTocRegion(doc: PmNode, blocks?: readonly Block[]): TocRegion | null {
  const ai = findAiTocRegion(doc, blocks)
  if (ai) return ai

  const top: Array<{ node: PmNode; from: number; to: number }> = []
  doc.forEach((node, offset) => {
    top.push({ node, from: offset, to: offset + node.nodeSize })
  })
  for (let i = 0; i < top.length; i++) {
    if (top[i].node.type.name !== 'docProtected') continue
    const xml = xmlOfBlock(top[i].node, blocks)
    if (/<w:instrText[^>]*>\s*TOC[\s\\]/.test(xml)) {
      const tocFrom = top[i].from
      let tocTo = top[i].to
      let depth = 0
      let j = i
      while (j < top.length) {
        const curXml = xmlOfBlock(top[j].node, blocks)
        depth += (curXml.match(/w:fldCharType="begin"/g) ?? []).length
        depth -= (curXml.match(/w:fldCharType="end"/g) ?? []).length
        tocTo = top[j].to
        j++
        if (depth <= 0) break
      }
      return {
        from: tocFrom,
        to: tocTo,
        hasTitleParagraph: false,
        hasLeadingPageBreak: false,
        tocFrom,
        tocTo,
        isAiToc: false,
      }
    }
  }
  for (let i = 0; i < top.length; i++) {
    if (!isTocLineNode(top[i].node)) continue
    const tocFrom = top[i].from
    let tocTo = top[i].to
    let j = i + 1
    while (j < top.length && isTocLineNode(top[j].node)) {
      tocTo = top[j].to
      j++
    }
    return {
      from: tocFrom,
      to: tocTo,
      hasTitleParagraph: false,
      hasLeadingPageBreak: false,
      tocFrom,
      tocTo,
      isAiToc: false,
    }
  }
  return null
}

interface TocRange {
  from: number
  to: number
}

const TOC_TITLE_LINE_RE = /^(?:mục\s*lục|table\s+of\s+contents|contents)\s*:?$/i
const STATIC_TOC_ENTRY_RE = /^.{2,}?(?:\t|\.{2,}|\s{2,})\d{1,4}\s*$/

function isTocHeadingBlock(node: PmNode, styles?: StyleMap): boolean {
  const txt = node.textContent.trim()
  if (TOC_TITLE_LINE_RE.test(txt)) return true
  const sid = typeof node.attrs?.styleId === 'string' ? node.attrs.styleId : ''
  const name = sid ? (styles?.get(sid)?.name ?? '') : ''
  return sid === 'TOCHeading' || /^toc\s*heading$/i.test(name)
}

function isStaticOrStyledTocLine(node: PmNode, styles?: StyleMap): boolean {
  if (isTocLineNode(node)) return true
  if (node.type.name !== 'docParagraph' && node.type.name !== 'docListItem') return false
  const txt = node.textContent.trim()
  if (!txt || txt.length > 260) return false
  const sid = typeof node.attrs?.styleId === 'string' ? node.attrs.styleId : ''
  const sName = sid ? (styles?.get(sid)?.name ?? '') : ''
  if (/^toc\s*[1-9]$/i.test(sid) || /^toc\s*[1-9]$/i.test(sName)) return true
  if (sid && styles && tocLevelOf(sid, styles as Map<string, StyleInfo>) !== null) return true
  return STATIC_TOC_ENTRY_RE.test(txt)
}

/**
 * Compute all existing TOC ranges (AI TOC, Word TOC fields, or manual/static
 * TOC blocks) so candidate scanning, appendix boundaries, and heading collection
 * never treat existing TOC lines as source headings.
 */
export function collectTocExclusionRanges(
  doc: PmNode,
  styles?: StyleMap,
  blocks?: readonly Block[],
): TocRange[] {
  const ranges: TocRange[] = []
  const primary = findAnyTocRegion(doc, blocks)
  const top: Array<{ node: PmNode; from: number; to: number }> = []
  doc.forEach((node, offset) => {
    top.push({ node, from: offset, to: offset + node.nodeSize })
  })

  if (primary) {
    let from = primary.from
    if (!primary.hasTitleParagraph) {
      const idx = top.findIndex((t) => t.from === primary.from)
      if (idx > 0 && isTocHeadingBlock(top[idx - 1].node, styles)) {
        from = top[idx - 1].from
      }
    }
    ranges.push({ from, to: primary.to })
  }

  for (let i = 0; i < top.length; i++) {
    const item = top[i]
    if (isTocLineNode(item.node)) {
      let j = i + 1
      while (j < top.length && isTocLineNode(top[j].node)) j++
      const from = i > 0 && isTocHeadingBlock(top[i - 1].node, styles) ? top[i - 1].from : item.from
      ranges.push({ from, to: top[j - 1].to })
      i = j - 1
      continue
    }
    if (isTocHeadingBlock(item.node, styles)) {
      let j = i + 1
      let matched = 0
      while (j < top.length) {
        const cur = top[j].node
        const curText = cur.textContent.trim()
        if (!curText && cur.type.name === 'docParagraph') {
          j++
          continue
        }
        if (isStaticOrStyledTocLine(cur, styles)) {
          matched++
          j++
          continue
        }
        break
      }
      if (matched >= 2) {
        ranges.push({ from: item.from, to: top[j - 1].to })
        i = j - 1
      }
    }
  }

  ranges.sort((a, b) => a.from - b.from)
  const merged: TocRange[] = []
  for (const r of ranges) {
    const prev = merged[merged.length - 1]
    if (prev && r.from <= prev.to) {
      prev.to = Math.max(prev.to, r.to)
    } else {
      merged.push({ ...r })
    }
  }
  return merged
}

function posInTocRanges(pos: number, ranges: readonly TocRange[]): boolean {
  for (const r of ranges) {
    if (pos >= r.from && pos < r.to) return true
    if (r.from > pos) break
  }
  return false
}

interface BodyTextNodeEntry {
  node: PmNode
  pos: number
  nodeType: 'docHeading' | 'docParagraph' | 'docListItem'
  inTable: boolean
  tableRowCols: number
}

function collectBodyTextNodes(
  doc: PmNode,
  excludeRanges: readonly TocRange[],
): BodyTextNodeEntry[] {
  const out: BodyTextNodeEntry[] = []
  doc.descendants((node, pos, parent) => {
    if (posInTocRanges(pos, excludeRanges)) return false
    if (isTocLineNode(node) || isAiTocTitleNode(node) || isPageBreakNode(node)) return false
    if (node.type.name === 'docProtected' || node.type.name === 'docCellBoxes') return false
    const type = node.type.name
    if (type === 'docHeading' || type === 'docParagraph' || type === 'docListItem') {
      const pName = parent?.type.name
      const inTable = pName === 'docTableCell' || pName === 'docTableHeader'
      let tableRowCols = 0
      if (inTable) {
        const $pos = doc.resolve(pos)
        for (let d = $pos.depth; d >= 1; d--) {
          if ($pos.node(d).type.name === 'docTableRow') {
            tableRowCols = $pos.node(d).childCount
            break
          }
        }
      }
      out.push({ node, pos, nodeType: type, inTable, tableRowCols })
      return false
    }
    return true
  })
  return out
}

function existingHeadingLevelOf(node: PmNode, styles?: StyleMap): number | null {
  if (node.type.name === 'docHeading') {
    return Math.min(Math.max(Number(node.attrs?.level) || 1, 1), 6)
  }
  if (node.type.name === 'docListItem' || node.type.name === 'docParagraph') {
    const direct = Number(node.attrs?.outlineLevel)
    if (direct >= 1 && direct <= 9) return Math.min(direct, 6)
    const styleId = typeof node.attrs?.styleId === 'string' ? node.attrs.styleId : ''
    const info = styleId ? styles?.get(styleId) : undefined
    if (info?.headingLevel && !info.headingOutlineOff) {
      return Math.min(Math.max(info.headingLevel, 1), 6)
    }
  }
  return null
}

function inspectParaCues(
  node: PmNode,
  styles?: StyleMap,
  docDefaults?: DocDefaults,
): {
  bold: boolean
  leadingBold: boolean
  fontSizePt: number | null
  align: string | null
  caps: boolean
} {
  const styleId = typeof node.attrs?.styleId === 'string' ? node.attrs.styleId : ''
  const styleDisplay = styleId ? styles?.get(styleId)?.display : undefined
  let boldChars = 0
  let totalChars = 0
  let firstNonEmptySeen = false
  let leadingBoldRunChars = 0
  let leadingBoldActive = true
  const sizeWeights = new Map<number, number>()

  node.forEach((child) => {
    if (!child.isText || !child.text) return
    const len = child.text.trim().length
    if (len === 0) return
    totalChars += len
    const hasBold = child.marks.some((m) => m.type.name === 'bold') || !!styleDisplay?.bold
    if (hasBold) boldChars += len
    if (!firstNonEmptySeen) {
      firstNonEmptySeen = true
      leadingBoldActive = hasBold
      if (hasBold) leadingBoldRunChars += len
    } else if (leadingBoldActive && hasBold) {
      leadingBoldRunChars += len
    } else {
      leadingBoldActive = false
    }
    const ts = child.marks.find((m) => m.type.name === 'docTextStyle')
    const szAttr = Number(ts?.attrs?.fontSize)
    const pt =
      Number.isFinite(szAttr) && szAttr > 0
        ? szAttr
        : styleDisplay?.sizeHalfPoints
          ? styleDisplay.sizeHalfPoints / 2
          : docDefaults?.sizeHalfPoints
            ? docDefaults.sizeHalfPoints / 2
            : 0
    if (pt > 0) sizeWeights.set(pt, (sizeWeights.get(pt) ?? 0) + len)
  })

  let dominantPt: number | null = null
  let bestWeight = -1
  for (const [pt, w] of sizeWeights) {
    if (w > bestWeight) {
      bestWeight = w
      dominantPt = pt
    }
  }
  const raw = node.textContent.trim()
  const hasLetters = /\p{L}/u.test(raw)
  const caps = hasLetters && raw === raw.toUpperCase() && raw !== raw.toLowerCase()
  const align =
    (typeof node.attrs?.align === 'string' ? node.attrs.align : null) ?? styleDisplay?.align ?? null
  const bold = totalChars > 0 && boldChars / totalChars >= 0.7
  const leadingBold = bold || leadingBoldRunChars >= 2
  return {
    bold,
    leadingBold,
    fontSizePt: dominantPt,
    align,
    caps,
  }
}

const STAR_BULLET_PREFIX_RE = /^([*•‣◦▪▫▸▹✓✔❖➢➣➤⇒])\s+/
const DASH_KW_BULLET_PREFIX_RE =
  /^([+\-–—])\s+(?=(?:chương|phần|tiểu\s*mục|mục\s*nhỏ|mục|bài|bước|giai\s*đoạn|phụ\s*lục|phu\s*luc|chapter|part|section|step|appendix|[IVXLCDM]+(?:\.|[:\-–—)]))\b)/i

function stripLeadingBullet(rawText: string): { bullet: string | null; core: string } {
  const trimmed = rawText.trim()
  const starMatch = STAR_BULLET_PREFIX_RE.exec(trimmed)
  if (starMatch) {
    return { bullet: starMatch[1], core: trimmed.slice(starMatch[0].length).trim() }
  }
  const dashMatch = DASH_KW_BULLET_PREFIX_RE.exec(trimmed)
  if (dashMatch) {
    return { bullet: dashMatch[1], core: trimmed.slice(dashMatch[0].length).trim() }
  }
  return { bullet: null, core: trimmed }
}

const APPENDIX_NUMBERED_RE =
  /^(?:phụ\s*lục|phu\s*luc|appendix)\s+(?:số\s*)?(?:[ivxlcdm]+|\d+|[A-Z])(?:\b|[:.\-–—]|\s|$)/i
const APPENDIX_BARE_RE = /^(?:phụ\s*lục|phu\s*luc|appendix)\s*[:\-–—.]?\s*$/i

export function isAppendixHeaderText(
  text: string,
  cues?: { bold?: boolean; caps?: boolean; align?: string | null; existingLevel?: number | null },
): { isHeader: boolean; isBare: boolean } {
  const { core: trimmed } = stripLeadingBullet(text)
  if (!trimmed || trimmed.length > MAX_CANDIDATE_TEXT_LEN) {
    return { isHeader: false, isBare: false }
  }
  if (APPENDIX_BARE_RE.test(trimmed)) {
    return { isHeader: true, isBare: true }
  }
  if (!APPENDIX_NUMBERED_RE.test(trimmed)) {
    return { isHeader: false, isBare: false }
  }
  const words = trimmed.split(/\s+/).filter(Boolean).length
  const hasDelimiterAfterTag =
    /^(?:phụ\s*lục|phu\s*luc|appendix)\s+(?:số\s*)?(?:[ivxlcdm]+|\d+|[A-Z])\s*[:.\-–—]/i.test(
      trimmed,
    )
  const looksLikeSentence =
    words > 14 &&
    /[.!?]$/.test(trimmed) &&
    !hasDelimiterAfterTag &&
    !cues?.bold &&
    !cues?.caps &&
    !cues?.existingLevel
  if (looksLikeSentence) return { isHeader: false, isBare: false }
  return { isHeader: true, isBare: false }
}

interface AppendixMembership {
  headerPosSet: Set<number>
  excludedPosSet: Set<number>
}

/**
 * Identify appendix header positions (1 TOC row each) and mark all internal
 * subheadings/content inside any appendix for exclusion.
 * If a bare "PHỤ LỤC" divider immediately precedes numbered "Phụ lục 1...",
 * the bare divider is excluded so each numbered appendix yields one TOC line.
 */
function computeAppendixMembership(
  doc: PmNode,
  excludeRanges: readonly TocRange[],
  styles?: StyleMap,
  docDefaults?: DocDefaults,
): AppendixMembership {
  const headerPosSet = new Set<number>()
  const excludedPosSet = new Set<number>()

  interface ScanItem {
    pos: number
    text: string
    isHeader: boolean
    isBare: boolean
  }

  const items: ScanItem[] = []
  for (const entry of collectBodyTextNodes(doc, excludeRanges)) {
    const text = entry.node.textContent.trim()
    if (!text) continue
    const cues = inspectParaCues(entry.node, styles, docDefaults)
    const existingLevel = existingHeadingLevelOf(entry.node, styles)
    const app = isAppendixHeaderText(text, { ...cues, existingLevel })
    items.push({
      pos: entry.pos,
      text,
      isHeader: app.isHeader,
      isBare: app.isBare,
    })
  }

  let inAppendix = false
  for (let i = 0; i < items.length; i++) {
    const it = items[i]
    if (it.isHeader) {
      inAppendix = true
      if (it.isBare) {
        let hasNumberedShortly = false
        for (let j = i + 1; j < items.length && j <= i + 3; j++) {
          if (items[j].isHeader && !items[j].isBare) {
            hasNumberedShortly = true
            break
          }
          if (items[j].text.length > 80) break
        }
        if (hasNumberedShortly) {
          excludedPosSet.add(it.pos)
          continue
        }
      }
      headerPosSet.add(it.pos)
      continue
    }
    if (inAppendix) {
      excludedPosSet.add(it.pos)
    }
  }

  return { headerPosSet, excludedPosSet }
}

export function filterHeadingsForAiToc(
  doc: PmNode,
  headings: HeadingRef[],
  styles?: StyleMap,
  docDefaults?: DocDefaults,
  blocks?: readonly Block[],
): HeadingRef[] {
  const excludeRanges = collectTocExclusionRanges(doc, styles, blocks)
  const { excludedPosSet } = computeAppendixMembership(doc, excludeRanges, styles, docDefaults)
  return headings.filter((h) => !excludedPosSet.has(h.pos))
}

const HEADING_PREFIX_RE =
  /^(?:chương|phần|tiểu\s*mục|mục\s*nhỏ|mục|bài|bước|giai\s*đoạn|chapter|part|section|step|appendix|phụ\s*lục|phu\s*luc|lời nói đầu|lời mở đầu|mở đầu|đặt vấn đề|giới thiệu|tổng quan|cơ sở lý thuyết|phương pháp|kết quả|thảo luận|kết luận|kiến nghị|tài liệu tham khảo|danh mục|tóm tắt|abstract|introduction|methodology|results|discussion|conclusion|references)\b|^(?:[ivxlcdm]+(?:\s*[:.\-–—)]|\s+)|[a-z]\)|\d+(?:\.\d+)*\s*(?:[:)\-–—]|\.(?=\s*\S)|\s+(?=\p{L})))/iu

function isLikelyHeadingCandidate(
  text: string,
  cues: {
    bold: boolean
    leadingBold: boolean
    fontSizePt: number | null
    align: string | null
    caps: boolean
  },
  isList: boolean,
  keepNext: boolean,
  bodySizePt: number,
  isAppendixHeader: boolean,
): boolean {
  if (!text || text.length > MAX_CANDIDATE_TEXT_LEN) return false
  if (isAppendixHeader) return true
  const { core } = stripLeadingBullet(text)
  const words = core.split(/\s+/).filter(Boolean).length
  if (HEADING_PREFIX_RE.test(core)) {
    const maxWords = cues.bold || cues.leadingBold || cues.caps ? 55 : 38
    return words <= maxWords
  }
  if (words > 36) return false
  if (cues.bold || cues.caps || keepNext) return true
  if (cues.leadingBold && text.length <= 180) {
    const sentenceBreaks = (text.match(/[.!?]\s+/g) ?? []).length
    if (sentenceBreaks < 2) return true
  }
  if (cues.fontSizePt !== null && cues.fontSizePt > bodySizePt + 0.5) return true
  if (cues.align === 'center' && text.length <= 130) return true
  if (isList && text.length <= 130) return true
  const sentenceBreaks = (text.match(/[.!?]\s+/g) ?? []).length
  if (sentenceBreaks >= 2) return false
  return text.length <= 110 && !/[.!?]$/.test(text)
}

/**
 * Scan the entire document (main body paragraphs, headings, lists, and table
 * cells in document order) to collect all candidate headings outside any existing
 * TOC and appendix internal content.
 */
export function extractTocCandidates(
  editor: Editor,
  styles?: StyleMap,
  docDefaults?: DocDefaults,
  blocks?: readonly Block[],
): TocCandidate[] {
  const doc = editor.state.doc
  const excludeRanges = collectTocExclusionRanges(doc, styles, blocks)
  const normalSizePt =
    (styles ? [...styles.values()].find((s) => s.isDefault)?.display?.sizeHalfPoints : undefined) ??
    docDefaults?.sizeHalfPoints ??
    22
  const bodySizePt = normalSizePt / 2

  const { headerPosSet, excludedPosSet } = computeAppendixMembership(
    doc,
    excludeRanges,
    styles,
    docDefaults,
  )

  const allShort: TocCandidate[] = []
  const prioritized: TocCandidate[] = []

  let nextId = 1
  for (const entry of collectBodyTextNodes(doc, excludeRanges)) {
    const { node, pos, nodeType, inTable, tableRowCols } = entry
    if (excludedPosSet.has(pos)) continue
    const text = node.textContent.trim()
    if (!text) continue
    const modelText = modelTextOf(redactNode(node.toJSON() as RedactableNode)).trim()
    if (!modelText) continue

    const existingLevel = existingHeadingLevelOf(node, styles)
    const cues = inspectParaCues(node, styles, docDefaults)
    const keepNext = !!node.attrs?.keepNext
    const isList = nodeType === 'docListItem'
    const isAppendixHeader = headerPosSet.has(pos)
    const { bullet, core } = stripLeadingBullet(text)
    const hasBulletPrefix = bullet !== null
    const styleId = typeof node.attrs?.styleId === 'string' ? node.attrs.styleId : null

    const candidate: TocCandidate = {
      id: nextId++,
      pos,
      nodeType,
      text,
      modelText,
      existingLevel,
      bold: cues.bold,
      leadingBold: cues.leadingBold,
      hasBulletPrefix,
      inTable,
      styleId,
      fontSizePt: cues.fontSizePt,
      align: cues.align,
      caps: cues.caps,
      isList,
      keepNext,
      ...(isAppendixHeader ? { isAppendixHeader: true } : {}),
    }
    if (text.length <= MAX_CANDIDATE_TEXT_LEN) allShort.push(candidate)
    if (existingLevel !== null) {
      prioritized.push(candidate)
      continue
    }
    // Inside multi-column layout/signature tables, avoid low-signal plain snippets
    // unless they look like structured headings, numbered labels, or styled titles.
    if (inTable && tableRowCols > 1) {
      const hasStrongTableHeadingSignal =
        isAppendixHeader ||
        HEADING_PREFIX_RE.test(core) ||
        keepNext ||
        (cues.fontSizePt !== null && cues.fontSizePt > bodySizePt + 0.5) ||
        cues.bold ||
        cues.leadingBold
      if (!hasStrongTableHeadingSignal) continue
    }
    if (isLikelyHeadingCandidate(text, cues, isList, keepNext, bodySizePt, isAppendixHeader)) {
      prioritized.push(candidate)
    }
  }

  return prioritized.length >= 2 || allShort.length <= 20 ? prioritized : allShort
}

export interface AiTocClassificationResult {
  ok: boolean
  items?: Array<{ id: number; level: number }>
  error?: string
}

function parseAiClassificationJson(
  raw: string,
  validIds: Set<number>,
): Array<{ id: number; level: number }> | null {
  let cleaned = raw.trim()
  const fence = /```(?:json)?\s*([\s\S]*?)```/i.exec(cleaned)
  if (fence) cleaned = fence[1].trim()
  const start = cleaned.indexOf('[')
  const end = cleaned.lastIndexOf(']')
  if (start === -1 || end <= start) return null
  let parsed: unknown
  try {
    parsed = JSON.parse(cleaned.slice(start, end + 1))
  } catch {
    return null
  }
  if (!Array.isArray(parsed)) return null
  const seen = new Set<number>()
  const out: Array<{ id: number; level: number }> = []
  for (const entry of parsed) {
    if (!entry || typeof entry !== 'object') continue
    const id = Number((entry as { id?: unknown }).id)
    const level = Number((entry as { level?: unknown }).level)
    if (!Number.isInteger(id) || !validIds.has(id) || seen.has(id)) continue
    seen.add(id)
    const clampedLevel = Math.min(Math.max(Math.round(level) || 1, 1), 6)
    out.push({ id, level: clampedLevel })
  }
  return out
}

/**
 * Ask the app's configured AI provider (`window.desktop.aiChat`) to classify
 * candidate paragraphs across the full document in batches of <= 100 candidates,
 * never sending full prose body text.
 */
export async function classifyTocCandidatesWithAi(
  candidates: TocCandidate[],
  messages: {
    unavailable: string
    emptyResponse: string
    invalidResponse: string
  },
): Promise<AiTocClassificationResult> {
  if (candidates.length === 0) return { ok: true, items: [] }
  if (
    typeof window === 'undefined' ||
    typeof window.desktop?.getAiSettings !== 'function' ||
    typeof window.desktop?.aiChat !== 'function'
  ) {
    return { ok: false, error: messages.unavailable }
  }

  const system =
    'You analyze candidate lines from a full report or research paper to identify all genuine Table of Contents headings and their hierarchy levels (1 to 6). ' +
    'Return ONLY a JSON array of objects [{"id": number, "level": number}] in document order. ' +
    'Rules: (1) Include EVERY genuine research section, chapter, numbered heading (e.g. I., II., III., 1., 3., 3.1, 3.3), or step heading (e.g. "* Bước 1:", "* Bước 2:", "* Bước 3:" even when styled as Normal/NormalWeb) regardless of inconsistent styling; exclude document cover title/author metadata, table/figure captions, footnotes, letterhead/signature blocks, and prose sentences. ' +
    '(2) Keep already-marked headings (cues containing h1..h6) and appendix title headers (cues containing appendix) unless clearly wrong. ' +
    '(3) Note that any subheadings inside appendices are already omitted: include each "Phụ lục 1", "Phụ lục 2", ... as a single Level 1 entry. ' +
    '(4) Preserve sequence continuity (e.g. if II exists include I, if 3.3 exists include 3.1 and 3.2, if * Bước 3/4/5 exist include * Bước 1 and * Bước 2). ' +
    '(5) Do NOT invent, rewrite, or return text—return ONLY the JSON array of {id, level}.'

  try {
    const settings = await window.desktop.getAiSettings()
    const order = new Map(candidates.map((c, idx) => [c.id, idx]))
    const merged: Array<{ id: number; level: number }> = []
    const seen = new Set<number>()

    for (let start = 0; start < candidates.length; start += AI_BATCH_SIZE) {
      const batch = candidates.slice(start, start + AI_BATCH_SIZE)
      const compactPayload = batch.map((c) => {
        const hints: string[] = []
        if (c.existingLevel) hints.push(`h${c.existingLevel}`)
        if (c.isAppendixHeader) hints.push('appendix')
        if (c.bold) hints.push('b')
        else if (c.leadingBold) hints.push('b-prefix')
        if (c.caps) hints.push('caps')
        if (c.fontSizePt) hints.push(`${c.fontSizePt}pt`)
        if (c.align === 'center') hints.push('center')
        if (c.hasBulletPrefix) hints.push('bullet')
        if (c.isList) hints.push('list')
        if (c.inTable) hints.push('table')
        if (c.styleId) hints.push(`style:${c.styleId}`)
        return {
          id: c.id,
          text: c.modelText.slice(0, MAX_CANDIDATE_TEXT_LEN),
          ...(hints.length > 0 ? { cues: hints.join(',') } : {}),
        }
      })

      const user = `Candidate lines (batch ${Math.floor(start / AI_BATCH_SIZE) + 1}):\n${JSON.stringify(compactPayload)}`
      const res = await window.desktop.aiChat({ system, user, settings })
      if (!res?.ok) {
        return { ok: false, error: res?.error || messages.unavailable }
      }
      const content = (res.content ?? '').trim()
      if (!content) {
        return { ok: false, error: messages.emptyResponse }
      }
      const validIds = new Set(batch.map((c) => c.id))
      const parsed = parseAiClassificationJson(content, validIds)
      if (!parsed) {
        return { ok: false, error: messages.invalidResponse }
      }
      for (const item of parsed) {
        if (seen.has(item.id)) continue
        seen.add(item.id)
        merged.push(item)
      }
    }

    // Ensure every explicitly detected Appendix header is included once (Level 1)
    for (const c of candidates) {
      if (c.isAppendixHeader && !seen.has(c.id)) {
        seen.add(c.id)
        merged.push({ id: c.id, level: 1 })
      }
    }

    merged.sort((a, b) => (order.get(a.id) ?? 0) - (order.get(b.id) ?? 0))
    return { ok: true, items: merged }
  } catch (err) {
    return {
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    }
  }
}

// ---- Heading Sequence Continuity Audit & Auto-Recovery ----

export interface ParsedSequenceMarker {
  familyKey: string
  rank: number
  num: number
  kind: 'roman' | 'arabic' | 'multi' | 'kw_arabic' | 'kw_roman'
  keywordDisplay?: string
  parentPrefix?: string
  bulletPrefix?: string
  rawLabel: string
}

const ROMAN_VALUES: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100 }

function parseRomanNumeral(raw: string): number | null {
  const s = raw.trim().toUpperCase()
  if (!/^[IVXLC]+$/.test(s)) return null
  let total = 0
  for (let i = 0; i < s.length; i++) {
    const cur = ROMAN_VALUES[s[i]]
    const next = i + 1 < s.length ? ROMAN_VALUES[s[i + 1]] : 0
    if (!cur) return null
    total += cur < next ? -cur : cur
  }
  if (total < 1 || total > 49) return null
  return toRomanNumeral(total) === s ? total : null
}

function toRomanNumeral(num: number): string {
  const table: Array<[number, string]> = [
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ]
  let n = Math.floor(num)
  let out = ''
  for (const [val, sym] of table) {
    while (n >= val) {
      out += sym
      n -= val
    }
  }
  return out
}

function normalizeKeywordKey(kw: string): string {
  return kw.trim().toLowerCase().replace(/\s+/g, '_')
}

function keywordRank(key: string): number {
  if (key === 'phần' || key === 'part') return 1
  if (key === 'chương' || key === 'chapter') return 2
  if (key === 'phụ_lục' || key === 'phu_luc' || key === 'appendix') return 2
  if (key === 'mục' || key === 'section') return 4
  if (key === 'tiểu_mục' || key === 'mục_nhỏ' || key === 'bài') return 7
  if (key === 'bước' || key === 'step' || key === 'giai_đoạn') return 8
  return 7
}

const KW_ARABIC_RE =
  /^(chương|phần|tiểu\s*mục|mục\s*nhỏ|mục|bài|bước|giai\s*đoạn|phụ\s*lục|phu\s*luc|chapter|part|section|step|appendix)\s+(?:số\s+)?(\d+)\b(?:\s*[:.\-–—)]|\s+|$)/i
const KW_ROMAN_RE =
  /^(chương|phần|mục|phụ\s*lục|phu\s*luc|chapter|part|section|appendix)\s+(?:số\s+)?([IVXLCDM]+)(?:\s*[:.\-–—]|\s+|$)/i
const MULTI_NUM_RE = /^(\d+(?:\.\d+)+)(?:\s*[:\-–—)]|\s+|(?:\.(?=\s*\S))|$)/
const STANDALONE_ROMAN_RE = /^([IVXLCDM]+)\s*(?:\.|[:\-–—])(?:\s*|$)/
const RELAXED_ROMAN_RE = /^([IVXLCDM]+)(?:\s*(?:\.|[:\-–—])?\s+|\s*$)/
const TOP_ARABIC_RE = /^(\d+)\s*(?:(?:\.|[:)\-–—])\s+\S|\.(?=\p{L}))/u

export function parseSequenceMarker(
  rawText: string,
  options?: { allowLooseRoman?: boolean },
): ParsedSequenceMarker | null {
  const { bullet, core: text } = stripLeadingBullet(rawText)
  if (!text) return null
  const bulletTag = bullet ? { bulletPrefix: bullet } : {}

  const kwNum = KW_ARABIC_RE.exec(text)
  if (kwNum) {
    const num = Number(kwNum[2])
    if (num >= 1 && num <= 200) {
      const kwKey = normalizeKeywordKey(kwNum[1])
      return {
        familyKey: `kw_arabic:${kwKey}`,
        rank: keywordRank(kwKey),
        num,
        kind: 'kw_arabic',
        keywordDisplay: kwNum[1].trim(),
        ...bulletTag,
        rawLabel: `${bullet ? `${bullet} ` : ''}${kwNum[1].trim()} ${num}`,
      }
    }
  }

  const kwRom = KW_ROMAN_RE.exec(text)
  if (kwRom) {
    const num = parseRomanNumeral(kwRom[2])
    if (num !== null) {
      const kwKey = normalizeKeywordKey(kwRom[1])
      return {
        familyKey: `kw_roman:${kwKey}`,
        rank: keywordRank(kwKey),
        num,
        kind: 'kw_roman',
        keywordDisplay: kwRom[1].trim(),
        ...bulletTag,
        rawLabel: `${bullet ? `${bullet} ` : ''}${kwRom[1].trim()} ${toRomanNumeral(num)}`,
      }
    }
  }

  const multi = MULTI_NUM_RE.exec(text)
  if (multi) {
    const parts = multi[1].split('.').map((p) => Number(p))
    if (parts.length >= 2 && parts.every((n) => Number.isInteger(n) && n >= 0 && n <= 200)) {
      const num = parts[parts.length - 1]
      if (num >= 1) {
        const parentPrefix = parts.slice(0, -1).join('.')
        return {
          familyKey: `multi:${parentPrefix}`,
          rank: Math.min(3 + parts.length, 6),
          num,
          kind: 'multi',
          parentPrefix,
          ...bulletTag,
          rawLabel: `${parentPrefix}.${num}`,
        }
      }
    }
  }

  const romRe = options?.allowLooseRoman ? RELAXED_ROMAN_RE : STANDALONE_ROMAN_RE
  const rom = romRe.exec(text)
  if (rom) {
    const num = parseRomanNumeral(rom[1])
    if (num !== null) {
      return {
        familyKey: 'roman',
        rank: 3,
        num,
        kind: 'roman',
        ...bulletTag,
        rawLabel: toRomanNumeral(num),
      }
    }
  }

  const arab = TOP_ARABIC_RE.exec(text)
  if (arab) {
    const num = Number(arab[1])
    if (num >= 1 && num <= 100) {
      return {
        familyKey: 'arabic',
        rank: 4,
        num,
        kind: 'arabic',
        ...bulletTag,
        rawLabel: `${num}.`,
      }
    }
  }

  return null
}

export function formatMarkerLabel(sample: ParsedSequenceMarker, num: number): string {
  const prefix = sample.bulletPrefix ? `${sample.bulletPrefix} ` : ''
  switch (sample.kind) {
    case 'roman':
      return toRomanNumeral(num)
    case 'arabic':
      return `mục ${num}`
    case 'multi':
      return `${sample.parentPrefix}.${num}`
    case 'kw_arabic':
      return `${prefix}${sample.keywordDisplay ?? ''} ${num}`.trim()
    case 'kw_roman':
      return `${prefix}${sample.keywordDisplay ?? ''} ${toRomanNumeral(num)}`.trim()
  }
}

function matchExpectedMarker(
  text: string,
  expectedFamilyKey: string,
  expectedNum: number,
  sample: ParsedSequenceMarker,
): ParsedSequenceMarker | null {
  const parsed = parseSequenceMarker(text, { allowLooseRoman: sample.kind === 'roman' })
  if (!parsed) return null
  if (parsed.familyKey === expectedFamilyKey && parsed.num === expectedNum) return parsed
  if (
    sample.kind === 'kw_arabic' &&
    parsed.kind === 'kw_arabic' &&
    parsed.num === expectedNum &&
    (parsed.familyKey.includes('mục') || sample.familyKey.includes('mục'))
  ) {
    return parsed
  }
  return null
}

interface ScopedFamilyState {
  lastNum: number
  lastPos: number
  lastText: string
  scopeStartPos: number
}

function isStepOrMinorFamily(familyKey: string): boolean {
  return (
    familyKey === 'kw_arabic:bước' ||
    familyKey === 'kw_arabic:step' ||
    familyKey === 'kw_arabic:giai_đoạn' ||
    familyKey === 'kw_arabic:tiểu_mục' ||
    familyKey === 'kw_arabic:mục_nhỏ'
  )
}

function resetChildFamilies(
  families: Map<string, ScopedFamilyState>,
  minRankExclusive: number,
  newScopeStartPos: number,
  resetMinorOnUnnumberedHeading = false,
): void {
  for (const [k] of families) {
    if (
      k === 'kw_arabic:phụ_lục' ||
      k === 'kw_arabic:appendix' ||
      k === 'kw_roman:phụ_lục' ||
      k === 'kw_roman:appendix'
    ) {
      continue
    }
    if (resetMinorOnUnnumberedHeading && isStepOrMinorFamily(k)) {
      families.delete(k)
      continue
    }
    const sampleRank =
      k === 'roman'
        ? 3
        : k === 'arabic'
          ? 4
          : k.startsWith('multi:')
            ? Math.min(3 + k.slice(6).split('.').length + 1, 6)
            : keywordRank(k.replace(/^kw_(?:arabic|roman):/, ''))
    if (sampleRank > minRankExclusive) {
      families.delete(k)
    }
  }
  void newScopeStartPos
}

interface ScanDocBlock {
  pos: number
  text: string
  existingLevel: number | null
  bold: boolean
  leadingBold: boolean
  caps: boolean
  isAppendixHeader: boolean
}

function collectEligibleScanBlocks(
  doc: PmNode,
  styles?: StyleMap,
  docDefaults?: DocDefaults,
  blocks?: readonly Block[],
): ScanDocBlock[] {
  const excludeRanges = collectTocExclusionRanges(doc, styles, blocks)
  const { headerPosSet, excludedPosSet } = computeAppendixMembership(
    doc,
    excludeRanges,
    styles,
    docDefaults,
  )
  const out: ScanDocBlock[] = []
  for (const entry of collectBodyTextNodes(doc, excludeRanges)) {
    if (excludedPosSet.has(entry.pos)) continue
    const text = entry.node.textContent.trim()
    if (!text) continue
    const cues = inspectParaCues(entry.node, styles, docDefaults)
    out.push({
      pos: entry.pos,
      text,
      existingLevel: existingHeadingLevelOf(entry.node, styles),
      bold: cues.bold,
      leadingBold: cues.leadingBold,
      caps: cues.caps,
      isAppendixHeader: headerPosSet.has(entry.pos),
    })
  }
  return out
}

export interface ContinuityAuditResult {
  items: TocPreviewItem[]
  gaps: TocSequenceGap[]
}

/**
 * Audit numbering continuity across selected TOC items (I -> II, 1 -> 2,
 * 3.1 -> 3.2 -> 3.3, * Bước 1/2 -> * Bước 3/4/5, Phụ lục 1 -> Phụ lục 2 -> 3).
 * - If a missing leading/intermediate heading exists in the document within the
 *   enclosing scope (preferring matching bullet prefix and bold cues), recover
 *   and insert it automatically.
 * - If truly absent from the document, report it cleanly in `gaps` without
 *   fabricating titles or modifying original text.
 */
export function auditAndRecoverSequenceContinuity(
  doc: PmNode,
  initialItems: TocPreviewItem[],
  candidates: readonly TocCandidate[],
  styles?: StyleMap,
  docDefaults?: DocDefaults,
  blocks?: readonly Block[],
): ContinuityAuditResult {
  const scanBlocks = collectEligibleScanBlocks(doc, styles, docDefaults, blocks)
  const itemByPos = new Map(initialItems.map((it) => [it.pos, it]))
  const candByPos = new Map(candidates.map((c) => [c.pos, c]))

  let working = [...initialItems].sort((a, b) => a.pos - b.pos)
  let nextSyntheticId =
    working.reduce(
      (max, it) => Math.max(max, it.id),
      candidates.reduce((m, c) => Math.max(m, c.id), 0),
    ) + 100

  const recoverInRange = (
    fromExclusivePos: number,
    toExclusivePos: number,
    marker: ParsedSequenceMarker,
    expectedNum: number,
    inferredLevel: number,
  ): TocPreviewItem | null => {
    let bestBlk: ScanDocBlock | null = null
    let bestScore = -1
    for (const blk of scanBlocks) {
      if (blk.pos <= fromExclusivePos || blk.pos >= toExclusivePos) continue
      if (itemByPos.get(blk.pos)?.checked) continue
      if (blk.existingLevel === null && blk.text.length > MAX_CANDIDATE_TEXT_LEN) continue
      const parsed = matchExpectedMarker(blk.text, marker.familyKey, expectedNum, marker)
      if (!parsed) continue
      let score = 0
      if (blk.existingLevel !== null) score += 5
      if (!!marker.bulletPrefix && parsed.bulletPrefix === marker.bulletPrefix) score += 4
      else if (!marker.bulletPrefix && !parsed.bulletPrefix) score += 2
      if (blk.bold || blk.leadingBold) score += 3
      if (blk.caps) score += 1
      if (blk.text.length <= 120) score += 1
      if (score > bestScore) {
        bestScore = score
        bestBlk = blk
      }
    }
    if (!bestBlk) return null
    const existingItem = itemByPos.get(bestBlk.pos)
    if (existingItem) {
      existingItem.checked = true
      existingItem.recovered = true
      if (!existingItem.existingLevel) existingItem.level = inferredLevel
      return existingItem
    }
    const cand = candByPos.get(bestBlk.pos)
    const created: TocPreviewItem = {
      id: cand?.id ?? nextSyntheticId++,
      pos: bestBlk.pos,
      text: bestBlk.text,
      level: bestBlk.existingLevel ?? inferredLevel,
      checked: true,
      existingLevel: bestBlk.existingLevel,
      pageText: '',
      recovered: true,
      ...(bestBlk.isAppendixHeader ? { isAppendixHeader: true } : {}),
    }
    itemByPos.set(bestBlk.pos, created)
    return created
  }

  for (let pass = 0; pass < 2; pass++) {
    let addedAny = false
    const active = working.filter((it) => it.checked).sort((a, b) => a.pos - b.pos)
    const families = new Map<string, ScopedFamilyState>()
    let activeScopeStart = -1

    for (const item of active) {
      const marker = parseSequenceMarker(item.text)
      if (!marker) {
        if (item.level <= 2 && !item.isAppendixHeader) {
          activeScopeStart = item.pos
          resetChildFamilies(families, 4, item.pos, true)
        }
        continue
      }

      // If a multi-level subheading (e.g. "3.1", "3.2", "3.3") is selected while its
      // parent section ("3.") exists in the current scope but was missed, recover the parent.
      if (marker.kind === 'multi' && marker.parentPrefix) {
        const parentParts = marker.parentPrefix.split('.').map((p) => Number(p))
        const parentNum = parentParts[parentParts.length - 1]
        if (Number.isInteger(parentNum) && parentNum >= 1) {
          const parentMarker: ParsedSequenceMarker =
            parentParts.length === 1
              ? {
                  familyKey: 'arabic',
                  rank: 4,
                  num: parentNum,
                  kind: 'arabic',
                  rawLabel: `${parentNum}.`,
                }
              : {
                  familyKey: `multi:${parentParts.slice(0, -1).join('.')}`,
                  rank: Math.min(3 + parentParts.length, 6),
                  num: parentNum,
                  kind: 'multi',
                  parentPrefix: parentParts.slice(0, -1).join('.'),
                  rawLabel: marker.parentPrefix,
                }
          const parentState = families.get(parentMarker.familyKey)
          if (!parentState || parentState.lastNum < parentNum) {
            const searchFrom = parentState?.lastPos ?? activeScopeStart
            const parentLevel = Math.max(1, item.level - 1)
            const recParent = recoverInRange(
              searchFrom,
              item.pos,
              parentMarker,
              parentNum,
              parentLevel,
            )
            if (recParent) addedAny = true
          }
        }
      }

      const prevState = families.get(marker.familyKey)
      if (!prevState) {
        const scopeStart = marker.rank <= 3 ? -1 : activeScopeStart
        if (marker.num > 1) {
          for (let missing = 1; missing < marker.num; missing++) {
            const rec = recoverInRange(scopeStart, item.pos, marker, missing, item.level)
            if (rec) addedAny = true
          }
        }
        families.set(marker.familyKey, {
          lastNum: marker.num,
          lastPos: item.pos,
          lastText: item.text,
          scopeStartPos: scopeStart,
        })
      } else {
        if (marker.num > prevState.lastNum + 1) {
          for (let missing = prevState.lastNum + 1; missing < marker.num; missing++) {
            const rec = recoverInRange(prevState.lastPos, item.pos, marker, missing, item.level)
            if (rec) addedAny = true
          }
        }
        prevState.lastNum = Math.max(prevState.lastNum, marker.num)
        prevState.lastPos = item.pos
        prevState.lastText = item.text
      }

      if (marker.rank <= 6) {
        activeScopeStart = item.pos
      }
      resetChildFamilies(families, marker.rank, item.pos, marker.rank <= 6)
    }

    if (!addedAny) break
    const mergedMap = new Map(working.map((it) => [it.pos, it]))
    for (const [pos, it] of itemByPos) {
      if (!mergedMap.has(pos)) mergedMap.set(pos, it)
    }
    working = [...mergedMap.values()].sort((a, b) => a.pos - b.pos)
  }

  const gaps = auditSequenceGaps(working)
  return { items: working, gaps }
}

/**
 * Pure gap audit on currently checked items (no document recovery/mutation).
 */
export function auditSequenceGaps(items: readonly TocPreviewItem[]): TocSequenceGap[] {
  const active = items.filter((it) => it.checked).sort((a, b) => a.pos - b.pos)
  const families = new Map<string, ScopedFamilyState>()
  const gaps: TocSequenceGap[] = []

  for (const item of active) {
    const marker = parseSequenceMarker(item.text)
    if (!marker) {
      if (item.level <= 2 && !item.isAppendixHeader) {
        resetChildFamilies(families, 4, item.pos, true)
      }
      continue
    }

    const prev = families.get(marker.familyKey)
    if (!prev) {
      if (marker.num > 1) {
        const missingLabels: string[] = []
        for (let k = 1; k < marker.num; k++) missingLabels.push(formatMarkerLabel(marker, k))
        gaps.push({
          id: `lead:${marker.familyKey}:${item.pos}`,
          kind: 'leading',
          missingLabels,
          beforePos: item.pos,
          beforeText: item.text,
        })
      }
      families.set(marker.familyKey, {
        lastNum: marker.num,
        lastPos: item.pos,
        lastText: item.text,
        scopeStartPos: -1,
      })
    } else {
      if (marker.num > prev.lastNum + 1) {
        const missingLabels: string[] = []
        for (let k = prev.lastNum + 1; k < marker.num; k++) {
          missingLabels.push(formatMarkerLabel(marker, k))
        }
        gaps.push({
          id: `gap:${marker.familyKey}:${prev.lastPos}:${item.pos}`,
          kind: 'between',
          missingLabels,
          beforePos: item.pos,
          beforeText: item.text,
          afterPos: prev.lastPos,
          afterText: prev.lastText,
        })
      }
      prev.lastNum = Math.max(prev.lastNum, marker.num)
      prev.lastPos = item.pos
      prev.lastText = item.text
    }

    resetChildFamilies(families, marker.rank, item.pos, marker.rank <= 6)
  }

  return gaps
}

function pickDominant<T>(counts: Map<T, number>): T | undefined {
  let best: T | undefined
  let bestCount = 0
  for (const [val, count] of counts) {
    if (count > bestCount) {
      bestCount = count
      best = val
    }
  }
  return best
}

/**
 * Inherit font family, font size, color, and line spacing from the active
 * document's styles/docDefaults and dominant body paragraphs — never a fixed font.
 */
export function resolveDocTocTypography(
  doc: PmNode,
  parsed?: ParsedDocFull,
  section?: SectionSettings | null,
): DocTocTypography {
  const styles = parsed?.styles
  const normal = parsed ? defaultParaDisplay(parsed) : undefined
  const dd = parsed?.docDefaults

  const fontWeights = new Map<string, number>()
  const sizeWeights = new Map<number, number>()
  const colorWeights = new Map<string, number>()
  const lineWeights = new Map<string, number>()
  let totalBodyWeight = 0

  doc.forEach((node) => {
    if (node.type.name !== 'docParagraph' || isAiTocTitleNode(node)) return
    const sid = typeof node.attrs?.styleId === 'string' ? node.attrs.styleId : ''
    const st = sid ? styles?.get(sid) : undefined
    if (st?.headingLevel && !st.headingOutlineOff) return
    const textLen = node.textContent.trim().length
    if (textLen === 0) return
    totalBodyWeight += textLen

    const ls = typeof node.attrs?.lineSpacing === 'number' ? node.attrs.lineSpacing : undefined
    const lr = typeof node.attrs?.lineRule === 'string' ? node.attrs.lineRule : undefined
    const lRaw = typeof node.attrs?.lineRawTwips === 'number' ? node.attrs.lineRawTwips : undefined
    if (ls || (lr && lRaw)) {
      const key = JSON.stringify({ ls, lr, lRaw })
      lineWeights.set(key, (lineWeights.get(key) ?? 0) + textLen)
    }

    node.forEach((child) => {
      if (!child.isText || !child.text) return
      const w = child.text.trim().length
      if (w === 0) return
      const ts = child.marks.find((m) => m.type.name === 'docTextStyle')
      if (!ts) return
      const ff = typeof ts.attrs?.fontFamily === 'string' ? ts.attrs.fontFamily.trim() : ''
      if (ff) fontWeights.set(ff, (fontWeights.get(ff) ?? 0) + w)
      const sz = Number(ts.attrs?.fontSize)
      if (Number.isFinite(sz) && sz > 0) {
        const hp = Math.round(sz * 2)
        sizeWeights.set(hp, (sizeWeights.get(hp) ?? 0) + w)
      }
      const clr = typeof ts.attrs?.color === 'string' ? ts.attrs.color.trim() : ''
      if (clr && clr !== 'auto') {
        const hex = clr.replace(/^#/, '')
        colorWeights.set(hex, (colorWeights.get(hex) ?? 0) + w)
      }
    })
  })

  const dominantFont =
    totalBodyWeight > 0 &&
    (fontWeights.get(pickDominant(fontWeights) ?? '') ?? 0) >= totalBodyWeight * 0.4
      ? pickDominant(fontWeights)
      : undefined
  const dominantSize =
    totalBodyWeight > 0 &&
    (sizeWeights.get(pickDominant(sizeWeights) ?? -1) ?? 0) >= totalBodyWeight * 0.4
      ? pickDominant(sizeWeights)
      : undefined
  const dominantColor =
    totalBodyWeight > 0 &&
    (colorWeights.get(pickDominant(colorWeights) ?? '') ?? 0) >= totalBodyWeight * 0.4
      ? pickDominant(colorWeights)
      : undefined
  const domLineKey = pickDominant(lineWeights)
  const dominantLine =
    domLineKey && (lineWeights.get(domLineKey) ?? 0) >= totalBodyWeight * 0.4
      ? (JSON.parse(domLineKey) as {
          ls?: number
          lr?: 'auto' | 'atLeast' | 'exact'
          lRaw?: number
        })
      : undefined

  const fontFamily =
    dominantFont ?? normal?.fontAscii ?? dd?.asciiFont ?? normal?.font ?? dd?.eastAsiaFont
  const eaFontFamily = normal?.font ?? dd?.eastAsiaFont ?? dominantFont
  const sizeHalfPoints = dominantSize ?? normal?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 22
  const rawColor = dominantColor ?? normal?.color ?? dd?.color
  const color = rawColor && rawColor !== 'auto' ? rawColor.replace(/^#/, '') : undefined

  const lineRule = dominantLine?.lr ?? normal?.lineRule ?? dd?.lineRule
  const lineRawTwips = dominantLine?.lRaw ?? normal?.lineRawTwips ?? dd?.lineRawTwips
  const lineSpacing = dominantLine?.ls ?? normal?.lineSpacing ?? dd?.lineSpacing

  const contentWidthTwips = section
    ? Math.max(2880, section.pageWidth - section.marginLeft - section.marginRight)
    : 9026

  const tocStyleIds: Partial<Record<number, string>> = {}
  let tocHeadingStyleId: string | undefined
  if (styles) {
    for (const info of styles.values()) {
      if (info.type !== 'paragraph') continue
      const lvl = tocLevelOf(info.styleId, styles)
      if (lvl !== null && !tocStyleIds[lvl]) tocStyleIds[lvl] = info.styleId
      if (
        !tocHeadingStyleId &&
        (info.styleId === 'TOCHeading' || /^toc\s*heading$/i.test(info.name))
      ) {
        tocHeadingStyleId = info.styleId
      }
    }
  }

  return {
    fontFamily,
    eaFontFamily,
    sizeHalfPoints,
    color,
    lineRule,
    lineRawTwips,
    lineSpacing,
    contentWidthTwips,
    tocStyleIds,
    hasTocHeadingStyle: !!tocHeadingStyleId,
    tocHeadingStyleId,
  }
}

/**
 * Build StyleUpsert definitions for any missing TOC1..TOC{maxLevel} styles so
 * saved DOCX files define them cleanly based on the document's default style.
 */
export function buildMissingTocStyleUpserts(
  maxLevel: number,
  typography: DocTocTypography,
  existingStyles?: StyleMap,
  options?: { flatLevel1?: boolean },
): Record<string, StyleUpsert> {
  const out: Record<string, StyleUpsert> = {}
  const baseId = defaultParagraphStyleId(existingStyles)
  const clampedMax = options?.flatLevel1 ? 1 : Math.min(Math.max(maxLevel, 1), 6)
  for (let lvl = 1; lvl <= clampedMax; lvl++) {
    if (typography.tocStyleIds[lvl]) continue
    const styleId = `TOC${lvl}`
    out[styleId] = {
      styleId,
      type: 'paragraph',
      name: `toc ${lvl}`,
      ...(baseId ? { basedOn: baseId, next: baseId } : {}),
      builtIn: true,
      quickFormat: false,
      pPr: {
        indentLeftTwips: options?.flatLevel1 ? 0 : lvl > 1 ? 220 * (lvl - 1) : 0,
        spaceAfterTwips: lvl === 1 ? 80 : 60,
        ...(typography.lineSpacing ? { lineSpacing: typography.lineSpacing } : {}),
        tabStops: [{ val: 'right', pos: typography.contentWidthTwips, leader: 'dot' }],
      },
      rPr: {
        ...(typography.fontFamily ? { font: typography.fontFamily } : {}),
        ...(typography.eaFontFamily ? { eastAsiaFont: typography.eaFontFamily } : {}),
        ...(typography.sizeHalfPoints ? { sizeHalfPoints: typography.sizeHalfPoints } : {}),
        ...(typography.color ? { color: typography.color } : {}),
      },
    }
  }
  return out
}

function collectUsedBookmarks(doc: PmNode): Set<string> {
  const used = new Set<string>()
  doc.descendants((node) => {
    for (const attr of ['bookmarks', 'hiddenBookmarks'] as const) {
      const list = node.attrs?.[attr] as string[] | null | undefined
      if (Array.isArray(list)) for (const name of list) used.add(name)
    }
    return true
  })
  return used
}

function existingTocBookmark(node: PmNode): string | undefined {
  const hidden = node.attrs?.hiddenBookmarks as string[] | null | undefined
  if (Array.isArray(hidden)) {
    const found = hidden.find((b) => /^_Toc\d+$/i.test(b) || b.startsWith('_Toc'))
    if (found) return found
  }
  const user = node.attrs?.bookmarks as string[] | null | undefined
  if (Array.isArray(user)) {
    const found = user.find((b) => b.startsWith('_Toc'))
    if (found) return found
  }
  return undefined
}

function mintTocBookmark(used: Set<string>): string {
  let n = 1
  while (used.has(`_TocDto${n}`)) n++
  const name = `_TocDto${n}`
  used.add(name)
  return name
}

/**
 * Apply confirmed heading selections from the preview modal WITHOUT modifying
 * any paragraph text, runs, or original visual formatting.
 * - Paragraphs already carrying a heading style preserve that style.
 * - Paragraphs styled as Normal / Normal (Web) / Body Text / table cells are
 *   marked only via `outlineOnly: true` / `outlineLevel` so their fonts, colors,
 *   alignments, and spacing remain untouched while still appearing in DOCX TOC.
 */
export function applyTocHeadingSelections(
  tr: Transaction,
  schema: Schema,
  selections: ReadonlyArray<{ pos: number; checked: boolean; level: number }>,
  docStyles?: StyleMap,
): number {
  let changed = 0
  const headingType = schema.nodes.docHeading
  const paraType = schema.nodes.docParagraph
  if (!headingType || !paraType) return 0

  for (const item of selections) {
    const node = tr.doc.nodeAt(item.pos)
    if (!node || !node.isTextblock) continue
    const curLevel = existingHeadingLevelOf(node, docStyles)
    const parentType = tr.doc.resolve(item.pos).parent.type.name
    const insideTableCell = parentType === 'docTableCell' || parentType === 'docTableHeader'

    if (!item.checked) {
      if (curLevel === null) continue
      if (node.type.name === 'docHeading') {
        const curStyleId = typeof node.attrs.styleId === 'string' ? node.attrs.styleId : null
        const isHeadingStyle = curStyleId ? !!docStyles?.get(curStyleId)?.headingLevel : false
        const { level: _l, outlineOnly: _o, ...rest } = node.attrs
        tr.setNodeMarkup(item.pos, paraType, {
          ...rest,
          styleId: isHeadingStyle ? null : curStyleId,
        })
        changed++
      } else if (node.type.name === 'docListItem' || node.type.name === 'docParagraph') {
        const curStyleId = typeof node.attrs.styleId === 'string' ? node.attrs.styleId : null
        const isHeadingStyle = curStyleId ? !!docStyles?.get(curStyleId)?.headingLevel : false
        tr.setNodeMarkup(item.pos, undefined, {
          ...node.attrs,
          outlineLevel: null,
          styleId: isHeadingStyle ? null : curStyleId,
        })
        changed++
      }
      continue
    }

    const level = Math.min(Math.max(Math.round(item.level) || 1, 1), 6)

    if (node.type.name === 'docListItem' || insideTableCell) {
      const curStyleId = typeof node.attrs.styleId === 'string' ? node.attrs.styleId : null
      const curStyleHasHeading = curStyleId
        ? !!docStyles?.get(curStyleId)?.headingLevel &&
          !docStyles?.get(curStyleId)?.headingOutlineOff
        : false
      if (curStyleHasHeading && docStyles?.get(curStyleId!)?.headingLevel === level) {
        if (node.attrs.outlineLevel !== null) {
          tr.setNodeMarkup(item.pos, undefined, { ...node.attrs, outlineLevel: null })
          changed++
        }
      } else if (Number(node.attrs.outlineLevel) !== level) {
        tr.setNodeMarkup(item.pos, undefined, {
          ...node.attrs,
          outlineLevel: level,
        })
        changed++
      }
      continue
    }

    if (node.type.name === 'docHeading') {
      const curStyleId = typeof node.attrs.styleId === 'string' ? node.attrs.styleId : null
      const curStyleInfo = curStyleId ? docStyles?.get(curStyleId) : undefined
      const keepsExistingHeadingStyle =
        !node.attrs.outlineOnly &&
        !!curStyleInfo?.headingLevel &&
        !curStyleInfo.headingOutlineOff &&
        curStyleInfo.headingLevel === level
      if (keepsExistingHeadingStyle) continue
      if (
        Number(node.attrs.level) !== level ||
        (!keepsExistingHeadingStyle && !node.attrs.outlineOnly)
      ) {
        tr.setNodeMarkup(item.pos, headingType, {
          ...node.attrs,
          level,
          outlineOnly: true,
        })
        changed++
      }
      continue
    }

    if (node.type.name === 'docParagraph') {
      tr.setNodeMarkup(item.pos, headingType, {
        ...node.attrs,
        level,
        outlineOnly: true,
      })
      changed++
    }
  }
  return changed
}

/**
 * Ensure every heading in `headings` carries a `_Toc...` bookmark in
 * `hiddenBookmarks`, returning the bookmark names aligned 1:1 with `headings`.
 */
export function ensureHeadingTocBookmarks(
  tr: Transaction,
  headings: readonly HeadingRef[],
): string[] {
  const used = collectUsedBookmarks(tr.doc)
  return headings.map((h) => {
    const node = tr.doc.nodeAt(h.pos)
    if (!node) return mintTocBookmark(used)
    const existing = existingTocBookmark(node)
    if (existing) return existing
    const name = mintTocBookmark(used)
    const prev = Array.isArray(node.attrs?.hiddenBookmarks)
      ? (node.attrs.hiddenBookmarks as string[])
      : []
    tr.setNodeMarkup(h.pos, undefined, {
      ...node.attrs,
      hiddenBookmarks: [...prev, name],
    })
    return name
  })
}

export function collectDocumentHeadingsOutsideToc(
  doc: PmNode,
  styles?: StyleMap,
  blocks?: readonly Block[],
  options?: { excludeAppendixSubheadings?: boolean },
): HeadingRef[] {
  const excludeRanges = collectTocExclusionRanges(doc, styles, blocks)
  const raw = collectHeadings(doc, styles, false, { includeTables: true }).filter(
    (h) => !posInTocRanges(h.pos, excludeRanges),
  )
  if (!options?.excludeAppendixSubheadings) return raw
  return filterHeadingsForAiToc(doc, raw, styles, undefined, blocks)
}

export function buildTocPageBreakNode(schema: Schema, label = 'Page Break'): PmNode {
  return schema.nodes.docProtected.create({
    docxIndex: null,
    blockType: 'passthrough',
    label,
    genXml: PAGE_BREAK_PARAGRAPH_XML,
    fieldDisplay: { kind: 'pageBreak' },
  })
}

export function buildTocTitleNode(
  schema: Schema,
  typography: DocTocTypography,
  titleText = AI_TOC_TITLE_TEXT,
): PmNode {
  const textStyleAttrs: Record<string, unknown> = {}
  if (typography.fontFamily) textStyleAttrs.fontFamily = typography.fontFamily
  if (typography.sizeHalfPoints) {
    textStyleAttrs.fontSize = Math.max(typography.sizeHalfPoints / 2 + 2, 13)
  }
  if (typography.color) textStyleAttrs.color = `#${typography.color}`

  const marks = [schema.marks.bold.create()]
  if (Object.keys(textStyleAttrs).length > 0 && schema.marks.docTextStyle) {
    marks.push(schema.marks.docTextStyle.create(textStyleAttrs))
  }

  return schema.nodes.docParagraph.create(
    {
      docxIndex: null,
      styleId: typography.tocHeadingStyleId ?? null,
      aiChanged: false,
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 160,
      keepNext: true,
      ...(typography.lineSpacing ? { lineSpacing: typography.lineSpacing } : {}),
      ...(typography.lineRule ? { lineRule: typography.lineRule } : {}),
      ...(typography.lineRawTwips ? { lineRawTwips: typography.lineRawTwips } : {}),
      hiddenBookmarks: [AI_TOC_TITLE_BOOKMARK],
    },
    schema.text(titleText, marks),
  )
}

export function buildTocLineNodes(
  schema: Schema,
  entries: TocEntry[],
  typography: DocTocTypography,
  fieldLabel: string,
  options?: { flatLevel1?: boolean; tocLevelRange?: number },
): PmNode[] {
  if (entries.length === 0) return []
  const flatLevel1 = options?.flatLevel1 !== false
  const effectiveEntries: TocEntry[] = flatLevel1
    ? entries.map((e) => ({ ...e, level: 1 }))
    : entries

  const tocOptions: TocFieldOptions = {
    rightTabPosTwips: typography.contentWidthTwips,
    styleIds: Object.keys(typography.tocStyleIds).length > 0 ? typography.tocStyleIds : undefined,
    runProps: {
      ...(typography.fontFamily ? { font: typography.fontFamily } : {}),
      ...(typography.eaFontFamily ? { eastAsiaFont: typography.eaFontFamily } : {}),
      ...(typography.sizeHalfPoints ? { sizeHalfPoints: typography.sizeHalfPoints } : {}),
      ...(typography.color ? { color: typography.color } : {}),
    },
    ...(typography.lineRule && typography.lineRawTwips
      ? { lineRule: typography.lineRule, lineRawTwips: typography.lineRawTwips }
      : typography.lineSpacing
        ? { lineRule: 'auto' as const, lineRawTwips: Math.round(typography.lineSpacing * 240) }
        : {}),
    spaceAfterTwips: 60,
    ...(flatLevel1
      ? {
          flatLevel1: true,
          leftIndentTwips: 0,
          tocLevelRange: options?.tocLevelRange ?? 6,
        }
      : {}),
  }
  const xmlList = generateTocFieldXml(effectiveEntries, tocOptions)
  return xmlList.map((xml, i) => {
    const entry = effectiveEntries[i]
    const lvl = flatLevel1 ? 1 : Math.min(Math.max(entry.level, 1), 6)
    const styleId = typography.tocStyleIds[lvl] ?? `TOC${lvl}`
    const hasExistingStyle = !!typography.tocStyleIds[lvl]
    const fieldDisplay: FieldDisplay = {
      kind: 'tocLine',
      left: entry.text,
      right: entry.pageNo !== undefined ? String(entry.pageNo) : '',
      level: lvl,
      ...(entry.anchor ? { anchor: entry.anchor } : {}),
      ...(typography.fontFamily ? { fontFamily: typography.fontFamily } : {}),
      ...(typography.eaFontFamily && typography.eaFontFamily !== typography.fontFamily
        ? { eaFontFamily: typography.eaFontFamily }
        : {}),
      ...(typography.sizeHalfPoints ? { szHalfPoints: typography.sizeHalfPoints } : {}),
      ...(typography.color ? { color: typography.color } : {}),
      ...(typography.lineRule ? { lineRule: typography.lineRule } : {}),
      ...(typography.lineRawTwips ? { lineRawTwips: typography.lineRawTwips } : {}),
      ...(typography.lineSpacing ? { lineSpacing: typography.lineSpacing } : {}),
      ...(flatLevel1
        ? { indentLeftTwips: 0 }
        : !hasExistingStyle && lvl > 1
          ? { indentLeftTwips: 220 * (lvl - 1) }
          : {}),
      leader: 'dot',
      rightTabTwips: typography.contentWidthTwips,
      spaceAfterTwips: 60,
    }
    return schema.nodes.docProtected.create({
      docxIndex: null,
      blockType: 'passthrough',
      styleId,
      label: fieldLabel,
      genXml: xml,
      fieldDisplay,
    })
  })
}

export function tocEntriesSignature(
  headings: ReadonlyArray<Pick<HeadingRef, 'level' | 'text'>>,
  pageDisplays: ReadonlyArray<string | undefined>,
  options?: { flatLevel1?: boolean },
): string {
  return headings
    .map((h, i) => `${options?.flatLevel1 ? 1 : h.level}:${h.text.trim()}:${pageDisplays[i] ?? ''}`)
    .join('\n')
}

export function storedTocSignature(doc: PmNode): string {
  const lines: string[] = []
  doc.forEach((node) => {
    if (!isTocLineNode(node)) return
    const fd = node.attrs.fieldDisplay as FieldDisplay
    lines.push(`${fd.level ?? 1}:${(fd.left ?? '').trim()}:${(fd.right ?? '').trim()}`)
  })
  return lines.join('\n')
}

export function hasDocumentToc(doc: PmNode, blocks?: readonly Block[]): boolean {
  return findAnyTocRegion(doc, blocks) !== null
}

const BASE_SECTPR_XML =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'

/**
 * Build a clean `<w:sectPr>` for the leading TOC section (Section 0): inherits
 * paper size, margins, orientation, columns, and docGrid from `sourceSectPrXml` /
 * `settings`, while removing header/footer references, `titlePg`, and page-number
 * restarts so the TOC section displays NO headers, footers, or page numbers.
 */
export function buildCleanTocSectPrXml(
  sourceSectPrXml: string | undefined,
  settings: SectionSettings,
): string {
  let xml =
    sourceSectPrXml && sourceSectPrXml.includes('<w:sectPr') ? sourceSectPrXml : BASE_SECTPR_XML
  xml = xml
    .replace(/<w:(?:headerReference|footerReference)\b[^>]*\/>/g, '')
    .replace(
      /<w:(?:headerReference|footerReference)\b[^>]*>[\s\S]*?<\/w:(?:headerReference|footerReference)>/g,
      '',
    )
    .replace(/<w:titlePg\b[^>]*\/>/g, '')
    .replace(/<w:titlePg\b[^>]*>[\s\S]*?<\/w:titlePg>/g, '')
    .replace(/<w:pgNumType\b[^>]*\/>/g, '')
    .replace(/<w:pgNumType\b[^>]*>[\s\S]*?<\/w:pgNumType>/g, '')
    .replace(/<w:type\b[^>]*\/>/g, '')
    .replace(/<w:type\b[^>]*>[\s\S]*?<\/w:type>/g, '')
  return applySectionSettings(xml, settings)
}

export function buildTocSectionBreakNode(schema: Schema, cleanSectPrXml: string): PmNode {
  return schema.nodes.docProtected.create({
    docxIndex: null,
    blockType: 'passthrough',
    label: 'Section break paragraph',
    previewText: '',
    genXml: `<w:p><w:pPr>${cleanSectPrXml}</w:pPr></w:p>`,
  })
}

export interface SplitSectionsForLeadingTocInput {
  sections: SectionInfo[]
  fallbackSection: SectionSettings | null
  titlePg: boolean
  header: HeaderFooter | null
  footer: HeaderFooter | null
  hfVariants: HfVariantsState
  sectionHfEdits: Record<string, HeaderFooter>
  hfLinks: Record<string, true>
  sectionsDirty: number[]
  pgNumDirtySections: number[]
  trailingStartType: SectionInfo['startType'] | null
  pgNumEdit: { fmt?: string; start?: number } | null
  hasExistingLeadingSectionBreak: boolean
  cleanTocSectPrXml?: string
}

export interface SplitSectionsForLeadingTocResult {
  nextSections: SectionInfo[]
  nextSectionHfEdits: Record<string, HeaderFooter>
  nextHfLinks: Record<string, true>
  nextSectionsDirty: number[]
  nextPgNumDirtySections: number[]
  nextTrailingStartType: SectionInfo['startType'] | null
  nextPgNumEdit: { fmt?: string; start?: number } | null
  changed: boolean
}

function emptyToUndefined(hf: HeaderFooter | null | undefined): HeaderFooter | undefined {
  if (!hf) return undefined
  if (!hf.text && !hf.pageNumber && !hf.paras?.length && !hf.pictureEdits) {
    return undefined
  }
  return hf
}

/**
 * Compute the 2-section state when placing the AI TOC at index 0:
 * - Section 0 (`TOC`): clean empty header/footer references, matches page geometry.
 * - Section 1 (`Body`): `startType = 'nextPage'`, `pageNumberStart = 1`, and preserves
 *   every original header/footer strip (migrating `docStrips` into `sectionHfEdits` when
 *   needed so becoming a multi-section doc never drops existing body headers/footers).
 */
export function buildSplitSectionsForLeadingToc(
  input: SplitSectionsForLeadingTocInput,
): SplitSectionsForLeadingTocResult {
  const {
    sections,
    fallbackSection,
    titlePg,
    header,
    footer,
    hfVariants,
    sectionHfEdits,
    hfLinks,
    sectionsDirty,
    pgNumDirtySections,
    trailingStartType,
    pgNumEdit,
    hasExistingLeadingSectionBreak,
  } = input

  // Already split into [TOC Section 0, Body Section 1, ...]
  if (hasExistingLeadingSectionBreak && sections.length >= 2) {
    const body = sections[1]!
    const needsBodyUpdate = body.startType !== 'nextPage' || body.pageNumberStart !== 1
    if (!needsBodyUpdate) {
      return {
        nextSections: sections,
        nextSectionHfEdits: sectionHfEdits,
        nextHfLinks: hfLinks,
        nextSectionsDirty: sectionsDirty,
        nextPgNumDirtySections: pgNumDirtySections,
        nextTrailingStartType: trailingStartType,
        nextPgNumEdit: pgNumEdit,
        changed: false,
      }
    }
    const nextSections = sections.map((s, i) =>
      i === 1 ? { ...s, startType: 'nextPage' as const, pageNumberStart: 1 } : s,
    )
    const bodyIsLast = sections.length === 2
    return {
      nextSections,
      nextSectionHfEdits: sectionHfEdits,
      nextHfLinks: hfLinks,
      nextSectionsDirty:
        bodyIsLast || sectionsDirty.includes(1) ? sectionsDirty : [...sectionsDirty, 1],
      nextPgNumDirtySections:
        bodyIsLast || pgNumDirtySections.includes(1)
          ? pgNumDirtySections
          : [...pgNumDirtySections, 1],
      nextTrailingStartType: bodyIsLast ? 'nextPage' : trailingStartType,
      nextPgNumEdit: bodyIsLast
        ? { fmt: pgNumEdit?.fmt ?? body.pageNumberFmt, start: 1 }
        : pgNumEdit,
      changed: true,
    }
  }

  const wasLoneSection = sections.length <= 1
  const origFirst: SectionInfo = sections[0]
    ? { ...sections[0] }
    : {
        firstBlockIndex: 0,
        lastBlockIndex: 0,
        startType: 'nextPage',
        settings: fallbackSection ? { ...fallbackSection } : { ...DEFAULT_SECTION },
        titlePg,
        headerRefs: {},
        footerRefs: {},
        sectPrXml: BASE_SECTPR_XML,
      }

  const cleanSectPrXml =
    input.cleanTocSectPrXml ?? buildCleanTocSectPrXml(origFirst.sectPrXml, origFirst.settings)

  const tocSec: SectionInfo = {
    firstBlockIndex: 0,
    lastBlockIndex: -1,
    pendingBreak: true,
    startType: origFirst.startType,
    settings: { ...origFirst.settings },
    titlePg: false,
    headerRefs: {},
    footerRefs: {},
    sectPrXml: cleanSectPrXml,
  }

  const bodyFirstSec: SectionInfo = {
    ...origFirst,
    startType: 'nextPage',
    pageNumberStart: 1,
    ...(wasLoneSection ? { titlePg: titlePg || origFirst.titlePg } : {}),
  }

  const nextSections = [tocSec, bodyFirstSec, ...sections.slice(1)]
  const nextSectionHfEdits = { ...sectionHfEdits }
  const nextHfLinks = { ...hfLinks }

  // Migrate document-level headers/footers onto Body Section 1 when moving from 1 -> 2+ sections
  // so Body Section 1 keeps its own strips while TOC Section 0 remains header/footer-free.
  if (wasLoneSection) {
    const stripTable: Array<{
      kind: HfKind
      variant: 'default' | 'first' | 'even'
      strip: HeaderFooter | undefined
      ref?: string
    }> = [
      {
        kind: 'header',
        variant: 'default',
        strip: emptyToUndefined(header),
        ref: bodyFirstSec.headerRefs.default,
      },
      {
        kind: 'footer',
        variant: 'default',
        strip: emptyToUndefined(footer),
        ref: bodyFirstSec.footerRefs.default,
      },
      {
        kind: 'header',
        variant: 'first',
        strip: emptyToUndefined(hfVariants.headerFirst),
        ref: bodyFirstSec.headerRefs.first,
      },
      {
        kind: 'footer',
        variant: 'first',
        strip: emptyToUndefined(hfVariants.footerFirst),
        ref: bodyFirstSec.footerRefs.first,
      },
      {
        kind: 'header',
        variant: 'even',
        strip: emptyToUndefined(hfVariants.headerEven),
        ref: bodyFirstSec.headerRefs.even,
      },
      {
        kind: 'footer',
        variant: 'even',
        strip: emptyToUndefined(hfVariants.footerEven),
        ref: bodyFirstSec.footerRefs.even,
      },
    ]
    for (const slot of stripTable) {
      const k = editKey(bodyFirstSec.lastBlockIndex, slot.kind, slot.variant)
      delete nextHfLinks[k]
      if (!nextSectionHfEdits[k] && !slot.ref && slot.strip) {
        nextSectionHfEdits[k] = slot.strip
      }
    }
  }

  const shiftedSectionsDirty = sectionsDirty.map((i) => i + 1)
  const shiftedPgNumDirty = pgNumDirtySections.map((i) => i + 1)
  const bodyIsLast = nextSections.length === 2

  return {
    nextSections,
    nextSectionHfEdits,
    nextHfLinks,
    nextSectionsDirty: bodyIsLast
      ? shiftedSectionsDirty
      : [...new Set([...shiftedSectionsDirty, 1])],
    nextPgNumDirtySections: bodyIsLast
      ? shiftedPgNumDirty
      : [...new Set([...shiftedPgNumDirty, 1])],
    nextTrailingStartType: bodyIsLast ? 'nextPage' : trailingStartType,
    nextPgNumEdit: bodyIsLast
      ? { fmt: pgNumEdit?.fmt ?? origFirst.pageNumberFmt, start: 1 }
      : pgNumEdit,
    changed: true,
  }
}

/**
 * Recompute and replace an existing TOC region, or insert a leading "MỤC LỤC" +
 * flat Level-1 TOC field at the start of the document followed by a Next-Page
 * Section Break separating Section 0 (TOC) from Section 1 (Research body).
 */
export function writeLeadingAiTocTransaction(
  tr: Transaction,
  schema: Schema,
  pageDisplays: ReadonlyArray<string | undefined>,
  typography: DocTocTypography,
  fieldLabel: string,
  styles?: StyleMap,
  blocks?: readonly Block[],
  options?: {
    targetRegion?: TocRegion | null
    includeTitle?: boolean
    titleText?: string
    cleanTocSectPrXml?: string
    flatLevel1?: boolean
  },
): { inserted: boolean; updated: boolean; entryCount: number; maxLevel: number } {
  const region =
    options?.targetRegion !== undefined ? options.targetRegion : findAiTocRegion(tr.doc, blocks)
  const isAiToc = region ? region.isAiToc : true
  const flatLevel1 = options?.flatLevel1 ?? isAiToc

  const headings = collectDocumentHeadingsOutsideToc(tr.doc, styles, blocks, {
    excludeAppendixSubheadings: isAiToc,
  })
  if (headings.length === 0) {
    return { inserted: false, updated: false, entryCount: 0, maxLevel: 1 }
  }
  const anchors = ensureHeadingTocBookmarks(tr, headings)
  let maxBodyLevel = 1
  const entries: TocEntry[] = headings.map((h, i) => {
    const bodyLvl = Math.min(Math.max(h.level, 1), 6)
    if (bodyLvl > maxBodyLevel) maxBodyLevel = bodyLvl
    return {
      level: flatLevel1 ? 1 : bodyLvl,
      text: h.text,
      pageNo: pageDisplays[i] ?? '',
      anchor: anchors[i],
    }
  })

  const includeTitle = options?.includeTitle ?? (region ? region.hasTitleParagraph : true)
  const nodes: PmNode[] = []
  if (includeTitle) {
    nodes.push(buildTocTitleNode(schema, typography, options?.titleText ?? AI_TOC_TITLE_TEXT))
  }
  nodes.push(
    ...buildTocLineNodes(schema, entries, typography, fieldLabel, {
      flatLevel1,
      tocLevelRange: maxBodyLevel,
    }),
  )

  if (region) {
    // Non-AI TOC updates or an AI TOC already anchored cleanly with a section break (or at pos 0)
    if (!region.isAiToc || region.hasTrailingSectionBreak || region.from === 0) {
      if (isAiToc && !region.hasTrailingSectionBreak && options?.cleanTocSectPrXml) {
        nodes.push(buildTocSectionBreakNode(schema, options.cleanTocSectPrXml))
      }
      const from = includeTitle ? region.from : region.tocFrom
      const to = region.to
      tr.replaceWith(from, to, nodes)
      return {
        inserted: false,
        updated: true,
        entryCount: entries.length,
        maxLevel: flatLevel1 ? 1 : maxBodyLevel,
      }
    }
    // Migrate legacy end-of-document AI TOC cleanly to document start (Section 0)
    tr.delete(region.from, region.to)
    if (options?.cleanTocSectPrXml) {
      nodes.push(buildTocSectionBreakNode(schema, options.cleanTocSectPrXml))
    }
    tr.insert(0, nodes)
    return {
      inserted: false,
      updated: true,
      entryCount: entries.length,
      maxLevel: flatLevel1 ? 1 : maxBodyLevel,
    }
  }

  if (options?.cleanTocSectPrXml) {
    nodes.push(buildTocSectionBreakNode(schema, options.cleanTocSectPrXml))
  }
  tr.insert(0, nodes)
  return {
    inserted: true,
    updated: false,
    entryCount: entries.length,
    maxLevel: flatLevel1 ? 1 : maxBodyLevel,
  }
}
