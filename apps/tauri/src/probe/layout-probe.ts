/**
 * Layout probe for the Word editor, engine-agnostic: the same code measures a
 * document in the Tauri build (WebKit) and in the Electron build (Chromium),
 * so tools/tauri/compare-layout.mjs can put the two side by side, and next to
 * Word's own numbers where a fixture has them.
 *
 * The measurements are the ones e2e/docs-truths.spec.ts asserts against the
 * Word truth fixtures (packages/docx-engine/tests/fixtures/truths), but taken
 * as raw values instead of pass/fail, plus a whole-document dump: page count,
 * the text each page starts with (pagination-corpus/baseline-word.json has
 * Word's), and the gapless geometry of every block.
 *
 * Runs inside the editor page. No imports: the Electron runner injects the
 * IIFE build of this file into a page it did not build.
 */

export interface ProbeCase {
  kind: string
  note?: string
  tol?: number
  block?: number
  page?: number
  control?: number
  from?: number
  to?: number
  nth?: number
  expect?: unknown
  status?: string
}

export interface CaseResult {
  kind: string
  note?: string
  /** the measured value in the same unit as `expect` (pt, page number, count…) */
  got: unknown
  error?: string
}

export interface ProbeResult {
  engine: string
  userAgent: string
  devicePixelRatio: number
  zoom: number
  settledMs: number
  pages: number
  pageStarts: string[]
  /** docxIndex → [top pt, height pt] in the gapless flow */
  blocks: Array<[number | null, number, number]>
  /** forced re-measure (fonts "loadingdone") reproduced pages and geometry */
  remeasureStable: boolean
  invariants: {
    gapBoundaryMismatch: number
    loopStops: number
    followUps: number
  }
  cases: CaseResult[]
  error?: string
}

interface DebugBlock {
  top: number
  height: number
  docxIndex: number | null
}

interface PageDebug {
  slices: Array<{ start: number; end: number }>
  followUps: number
  retriggerLog: string[]
  loopStops?: number
  gapBoundaryMismatch?: number
  blocks: DebugBlock[]
  tableRows: Array<{ top: number; rows: Array<{ h: number }> }>
}

const PT_PER_PX = 72 / 96

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

function debug(): PageDebug | undefined {
  return (window as unknown as { __pageDebug?: PageDebug }).__pageDebug
}

function zoomOf(el: Element | null): number {
  const host = el?.closest('.doc-zoom') as HTMLElement | null
  return host ? parseFloat(getComputedStyle(host).zoom || '1') || 1 : 1
}

function snapshot(): PageDebug {
  const dbg = debug()
  if (!dbg) throw new Error('no __pageDebug snapshot')
  return {
    slices: dbg.slices,
    followUps: dbg.followUps,
    retriggerLog: [...(dbg.retriggerLog ?? [])],
    loopStops: dbg.loopStops,
    gapBoundaryMismatch: dbg.gapBoundaryMismatch,
    blocks: dbg.blocks.map((b) => ({ ...b })),
    tableRows: dbg.tableRows,
  }
}

/** wait until pagination stops mutating (page count, last page bottom, block geometry) */
async function settle(timeoutMs = 60_000): Promise<PageDebug> {
  const deadline = Date.now() + timeoutMs
  while (!document.querySelector('.doc-page')) {
    if (Date.now() > deadline) throw new Error('the document never showed a page')
    await sleep(200)
  }
  await document.fonts.ready
  let prev = ''
  let stableSince = Date.now()
  while (Date.now() < deadline) {
    const pages = document.querySelectorAll('.doc-page')
    const last = pages[pages.length - 1]
    const geo = debug()
      ?.blocks.map((b) => `${Math.round(b.top * 4)}/${Math.round(b.height * 4)}`)
      .join(',')
    const cur = `${pages.length}:${last ? Math.round(last.getBoundingClientRect().bottom) : 0}:${geo ?? ''}`
    if (cur !== prev) {
      prev = cur
      stableSince = Date.now()
    } else if (geo !== undefined && Date.now() - stableSince > 2_000) {
      return snapshot()
    }
    await sleep(200)
  }
  throw new Error(`doc layout never settled (last: ${prev.slice(0, 80)})`)
}

function blockAt(dbg: PageDebug, docxIndex: number): DebugBlock {
  const b = dbg.blocks.find((x) => x.docxIndex === docxIndex)
  if (!b) throw new Error(`no block with docxIndex ${docxIndex}`)
  return b
}

function pageOfBlock(dbg: PageDebug, docxIndex: number): number {
  const b = blockAt(dbg, docxIndex)
  const i = dbg.slices.findIndex((s) => b.top >= s.start - 0.5 && b.top < s.end)
  if (i < 0) throw new Error(`block ${docxIndex} at ${b.top} lies on no page`)
  return i + 1
}

const BLOCK_SEL = (docxIndex: number) => `.editor-scroll .ProseMirror > [data-idx="${docxIndex}"]`

function blockEl(docxIndex: number): HTMLElement {
  const el = document.querySelector<HTMLElement>(BLOCK_SEL(docxIndex))
  if (!el) throw new Error(`no block element ${BLOCK_SEL(docxIndex)}`)
  return el
}

function singleLineBoxPx(docxIndex: number): number {
  const el = blockEl(docxIndex)
  const range = document.createRange()
  range.selectNodeContents(el)
  const tops = new Set(Array.from(range.getClientRects()).map((r) => Math.round(r.top)))
  if (tops.size !== 1)
    throw new Error(`block ${docxIndex} lays out ${tops.size} lines, expected one`)
  const cs = getComputedStyle(el)
  const inner =
    el.getBoundingClientRect().height -
    (parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom)) -
    (parseFloat(cs.borderTopWidth) + parseFloat(cs.borderBottomWidth))
  return inner / zoomOf(el)
}

function firstTextTopPx(docxIndex: number): number {
  const pm = document.querySelector('.editor-scroll .ProseMirror')
  const el = blockEl(docxIndex)
  if (!pm) throw new Error('no editor')
  const first = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()
  if (!first) throw new Error(`block ${docxIndex} has no text`)
  const range = document.createRange()
  range.selectNodeContents(first)
  const rect = range.getClientRects()[0]
  return (rect.top - pm.getBoundingClientRect().top) / zoomOf(el)
}

function pictureBoxPt(docxIndex: number, nth: number): { x: number; right: number } {
  const el = blockEl(docxIndex)
  const paper = el.closest('.doc-page')
  if (!paper) throw new Error(`block ${docxIndex} is on no page`)
  const img = el.querySelectorAll<HTMLElement>('img.doc-inline-img')[nth]
  if (!img) throw new Error(`block ${docxIndex} has no picture ${nth}`)
  const zoom = zoomOf(el)
  const r = img.getBoundingClientRect()
  const left = paper.getBoundingClientRect().left
  const pt = (px: number) => (px / zoom) * PT_PER_PX
  return { x: pt(r.left - left), right: pt(r.right - left) }
}

interface Frame {
  top: number
  bottom: number
}

/** page frames rebuilt from the gap widgets, like pageFramesFromGaps */
function pageFrames(): { frames: Frame[]; wrapTop: number; zoom: number } {
  const pm = document.querySelector('.editor-scroll .ProseMirror')
  const wrap = pm?.closest('.page-wrap') as HTMLElement | null
  if (!pm || !wrap) throw new Error('no editor page wrap')
  const zoom = zoomOf(pm)
  const wr = wrap.getBoundingClientRect()
  const gaps = Array.from(
    wrap.querySelectorAll<HTMLElement>('.page-gap:not(.page-gap-carry), .page-gap-cut'),
  )
    .map((g) => {
      const r = g.getBoundingClientRect()
      const cs = getComputedStyle(g)
      return {
        top: (r.top - wr.top) / zoom,
        height: r.height / zoom,
        mb: parseFloat(cs.getPropertyValue('--gap-mb')) || 0,
        mt: parseFloat(cs.getPropertyValue('--gap-mt')) || 0,
      }
    })
    .sort((a, b) => a.top - b.top)
  const frames: Frame[] = []
  let top = 0
  for (const g of gaps) {
    frames.push({ top, bottom: g.top + g.mb })
    top = g.top + g.height - g.mt
  }
  frames.push({ top, bottom: wr.height / zoom })
  return { frames, wrapTop: wr.top, zoom }
}

const inBody = (node: Node) =>
  !node.parentElement?.closest('.page-gap, .page-gap-cut, .page-float-host')

function pageTextTopPt(pageNo: number, part: 'body' | 'header' = 'body'): number {
  const pm = document.querySelector('.editor-scroll .ProseMirror')
  const wrap = pm?.closest('.page-wrap') as HTMLElement | null
  if (!pm || !wrap) throw new Error('no editor page wrap')
  const { frames, wrapTop, zoom } = pageFrames()
  const f = frames[pageNo - 1]
  if (!f) throw new Error(`no page frame ${pageNo} (${frames.length} pages)`)
  const inHeader = (node: Node) => {
    const strip = node.parentElement?.closest<HTMLElement>('.page-hf-header, .page-gap-hf')
    if (!strip) return false
    return strip.classList.contains('page-gap-hf')
      ? strip.dataset.hfKind === 'header' && strip.dataset.hfPageIdx === String(pageNo - 1)
      : pageNo === 1
  }
  const root = part === 'header' ? wrap : pm
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode: (node) =>
      node.textContent &&
      node.textContent.trim() !== '' &&
      (part === 'header' ? inHeader(node) : inBody(node))
        ? NodeFilter.FILTER_ACCEPT
        : NodeFilter.FILTER_REJECT,
  })
  let best = Infinity
  for (let t = walker.nextNode(); t; t = walker.nextNode()) {
    const range = document.createRange()
    range.selectNodeContents(t)
    for (const r of Array.from(range.getClientRects())) {
      const y = (r.top - wrapTop) / zoom
      if (r.height === 0 || y < f.top - 0.5 || y >= f.bottom) continue
      if (y < best) best = y
    }
  }
  if (best === Infinity) throw new Error(`no ${part} text on page ${pageNo}`)
  return (best - f.top) * PT_PER_PX
}

function headerInkInClip(pageNo: number): boolean {
  const strip =
    pageNo === 1
      ? document.querySelector<HTMLElement>('.page-wrap .page-hf-header:not(.page-gap-hf)')
      : document.querySelector<HTMLElement>(
          `.page-gap-hf.page-hf-header[data-hf-page-idx="${pageNo - 1}"]`,
        )
  if (!strip) throw new Error(`no header strip on page ${pageNo}`)
  const cs = getComputedStyle(strip)
  const margin = cs.overflow === 'clip' ? parseFloat(cs.overflowClipMargin) || 0 : 0
  const r = strip.getBoundingClientRect()
  const walker = document.createTreeWalker(strip, NodeFilter.SHOW_TEXT, {
    acceptNode: (node) =>
      node.textContent && node.textContent.trim() !== ''
        ? NodeFilter.FILTER_ACCEPT
        : NodeFilter.FILTER_REJECT,
  })
  let inside = true
  let seen = false
  for (let t = walker.nextNode(); t; t = walker.nextNode()) {
    const range = document.createRange()
    range.selectNodeContents(t)
    for (const b of Array.from(range.getClientRects())) {
      if (b.height === 0) continue
      seen = true
      if (b.top < r.top - margin - 0.5 || b.bottom > r.bottom + margin + 0.5) inside = false
    }
  }
  if (!seen) throw new Error(`no header text on page ${pageNo}`)
  return inside
}

function nestedTableTopPt(docxIndex: number, nth: number): number {
  const nested = document.querySelectorAll<HTMLElement>(`${BLOCK_SEL(docxIndex)} td table`)[nth]
  if (!nested) throw new Error(`no nested table ${nth} in block ${docxIndex}`)
  const td = nested.closest('td')!
  const cs = getComputedStyle(td)
  const contentTop =
    td.getBoundingClientRect().top + parseFloat(cs.borderTopWidth) + parseFloat(cs.paddingTop)
  return ((nested.getBoundingClientRect().top - contentTop) / zoomOf(td)) * PT_PER_PX
}

function mathBoxPt(docxIndex: number, nth: number): number {
  const el = document.querySelectorAll<HTMLElement>(
    `${BLOCK_SEL(docxIndex)} span[data-inline-math]`,
  )[nth]
  if (!el) throw new Error(`no equation ${nth} in block ${docxIndex}`)
  return (el.getBoundingClientRect().height / zoomOf(el)) * PT_PER_PX
}

/** the first `length` characters of body text on each page */
function pageStarts(length = 40): string[] {
  const pm = document.querySelector('.editor-scroll .ProseMirror')
  if (!pm) return []
  const { frames, wrapTop, zoom } = pageFrames()
  const nodes: Text[] = []
  const walker = document.createTreeWalker(pm, NodeFilter.SHOW_TEXT, {
    acceptNode: (node) =>
      node.textContent && node.textContent.trim() !== '' && inBody(node)
        ? NodeFilter.FILTER_ACCEPT
        : NodeFilter.FILTER_REJECT,
  })
  for (let t = walker.nextNode(); t; t = walker.nextNode()) nodes.push(t as Text)
  const yOf = (node: Text, start: number, end: number): number | null => {
    const range = document.createRange()
    range.setStart(node, start)
    range.setEnd(node, end)
    const rects = Array.from(range.getClientRects()).filter((r) => r.height > 0)
    return rects.length ? (rects[0].top - wrapTop) / zoom : null
  }
  const lastY = (node: Text): number | null => {
    const range = document.createRange()
    range.selectNodeContents(node)
    const rects = Array.from(range.getClientRects()).filter((r) => r.height > 0)
    return rects.length ? (rects[rects.length - 1].top - wrapTop) / zoom : null
  }
  const out: string[] = []
  let from = 0
  for (const f of frames) {
    let text = ''
    for (let i = from; i < nodes.length && text.length < length; i++) {
      const node = nodes[i]
      if (text === '') {
        const end = lastY(node)
        if (end === null || end < f.top - 0.5) {
          from = i + 1
          continue
        }
        const first = yOf(node, 0, Math.min(1, node.length))
        if (first !== null && first >= f.bottom) break
        // first character of this node that sits on the page
        let lo = 0
        let hi = node.length - 1
        while (lo < hi) {
          const mid = (lo + hi) >> 1
          const y = yOf(node, mid, mid + 1)
          if (y !== null && y >= f.top - 0.5) hi = mid
          else lo = mid + 1
        }
        text = (node.textContent ?? '').slice(lo)
        from = i
      } else {
        text += node.textContent ?? ''
      }
    }
    out.push(text.replace(/\s+/g, ' ').trim().slice(0, length))
  }
  return out
}

function measure(dbg: PageDebug, c: ProbeCase): unknown {
  switch (c.kind) {
    case 'pages':
      return dbg.slices.length
    case 'blockPage':
      return pageOfBlock(dbg, c.block!)
    case 'pageTextTopPt':
      return pageTextTopPt(c.page!)
    case 'headerTextTopPt':
      return pageTextTopPt(c.page!, 'header')
    case 'headerInkInClip':
      return headerInkInClip(c.page!)
    case 'pageTextTopDeltaPt':
      return pageTextTopPt(c.page!) - pageTextTopPt(c.control!)
    case 'blockTopDeltaPt':
      return (blockAt(dbg, c.to!).top - blockAt(dbg, c.from!).top) * PT_PER_PX
    case 'textTopDeltaPt':
      blockAt(dbg, c.from!)
      blockAt(dbg, c.to!)
      return (firstTextTopPx(c.to!) - firstTextTopPx(c.from!)) * PT_PER_PX
    case 'blockHeightPt':
    case 'tableHeightPt':
      return blockAt(dbg, c.block!).height * PT_PER_PX
    case 'rowHeightsPt': {
      const b = blockAt(dbg, c.block!)
      const rows = dbg.tableRows.find((r) => Math.abs(r.top - b.top) < 0.5)
      if (!rows) throw new Error(`no table rows at top ${b.top}`)
      return rows.rows.map((r) => r.h * PT_PER_PX)
    }
    case 'gridLineBox':
      return singleLineBoxPx(c.block!) * PT_PER_PX
    case 'nestedTableTopPt':
      return nestedTableTopPt(c.block!, c.nth ?? 0)
    case 'pictureBoxPt':
      return pictureBoxPt(c.block!, c.nth ?? 0)
    case 'mathLinePt':
      return mathBoxPt(c.block!, c.nth ?? 0)
    default:
      throw new Error(`unknown case kind "${c.kind}"`)
  }
}

const round = (n: number) => Math.round(n * 1000) / 1000

export async function runLayoutProbe(
  cases: ProbeCase[] = [],
  engine = 'unknown',
): Promise<ProbeResult> {
  const started = Date.now()
  const result: ProbeResult = {
    engine,
    userAgent: navigator.userAgent,
    devicePixelRatio: window.devicePixelRatio,
    zoom: 1,
    settledMs: 0,
    pages: 0,
    pageStarts: [],
    blocks: [],
    remeasureStable: false,
    invariants: { gapBoundaryMismatch: 0, loopStops: 0, followUps: 0 },
    cases: [],
  }
  try {
    const dbg = await settle()
    result.settledMs = Date.now() - started
    result.zoom = zoomOf(document.querySelector('.editor-scroll .ProseMirror'))
    document.fonts.dispatchEvent(new Event('loadingdone'))
    await sleep(400)
    const again = await settle()
    result.remeasureStable =
      again.slices.length === dbg.slices.length &&
      again.blocks.length === dbg.blocks.length &&
      dbg.blocks.every(
        (b, i) =>
          Math.abs(again.blocks[i].top - b.top) + Math.abs(again.blocks[i].height - b.height) < 0.5,
      )
    result.pages = again.slices.length
    result.blocks = again.blocks.map((b) => [
      b.docxIndex,
      round(b.top * PT_PER_PX),
      round(b.height * PT_PER_PX),
    ])
    result.invariants = {
      gapBoundaryMismatch: again.gapBoundaryMismatch ?? 0,
      loopStops: again.loopStops ?? 0,
      followUps: again.followUps,
    }
    try {
      result.pageStarts = pageStarts()
    } catch (error) {
      result.pageStarts = [`(error: ${String(error)})`]
    }
    for (const c of cases) {
      const entry: CaseResult = { kind: c.kind, got: null }
      if (c.note) entry.note = c.note
      try {
        const got = measure(again, c)
        entry.got =
          typeof got === 'number'
            ? round(got)
            : Array.isArray(got)
              ? got.map((v) => (typeof v === 'number' ? round(v) : v))
              : got
      } catch (error) {
        entry.error = String(error instanceof Error ? error.message : error)
      }
      result.cases.push(entry)
    }
  } catch (error) {
    result.error = String(error instanceof Error ? error.message : error)
  }
  return result
}
