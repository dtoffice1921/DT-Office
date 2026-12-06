import { useRef, useState } from 'react'
import type {
  MouseEvent as ReactMouseEvent,
  PointerEvent as ReactPointerEvent,
  KeyboardEvent as ReactKeyboardEvent,
  RefObject,
} from 'react'
import type { Editor } from '@tiptap/core'
import type { SectionSettings, TabStop } from '@dtoffice/docx-engine'
import { t, type StringKey } from '../i18n/locale'
import { useMeasurement } from '../use-measurement'
import type { MeasurementUnit } from '../units'

const twipsToPx = (twips: number) => (twips / 1440) * 96

const snapDpr = (px: number): number => {
  const dpr =
    typeof window !== 'undefined' && window.devicePixelRatio > 0 ? window.devicePixelRatio : 1
  return Math.round(px * dpr) / dpr
}

/** Largest page width/height the ruler will lay out: ticks, zones and default-stop
 *  guides all derive from it, so a corrupt/huge section cannot OOM the tab. */
export const MAX_RULER_INCHES = 50
const MAX_RULER_TWIPS = MAX_RULER_INCHES * 1440
/** Keyboard nudge step (Word snap grid) and Shift-nudge step. */
export const RULER_SNAP_TWIPS = 60
/** Word snaps indent and margin markers to 1/16 in (Option disables it). */
export const INDENT_SNAP_TWIPS = 90
/** Word refuses a margin drag that leaves less than half an inch of body. */
export const MIN_BODY_TWIPS = 720
const DEFAULT_TAB_TWIPS = 720

export interface RulerDims {
  /** finite page width in twips actually laid out */
  pageWidth: number
  marginLeft: number
  marginRight: number
  /** whole inches ticked, capped */
  inches: number
}

/** Section geometry arrives from the file: coerce to finite, in-range dims. */
export function rulerDims(section: SectionSettings): RulerDims {
  const finite = (v: unknown, fallback: number): number =>
    typeof v === 'number' && Number.isFinite(v) && v >= 0 ? v : fallback
  const pageWidth = Math.min(finite(section.pageWidth, 12240), MAX_RULER_TWIPS)
  const marginLeft = Math.min(finite(section.marginLeft, 1440), pageWidth)
  const marginRight = Math.min(finite(section.marginRight, 1440), pageWidth)
  const inches = Math.floor(pageWidth / 1440)
  return { pageWidth, marginLeft, marginRight, inches }
}

/** Vertical section geometry coerced to finite, in-range twips. */
export function verticalRulerDims(section: SectionSettings): {
  pageHeight: number
  marginTop: number
  marginBottom: number
} {
  const finite = (v: unknown, fallback: number): number =>
    typeof v === 'number' && Number.isFinite(v) && v >= 0 ? v : fallback
  const pageHeight = Math.min(finite(section.pageHeight, 15840), MAX_RULER_TWIPS)
  const marginTop = Math.min(finite(section.marginTop, 1440), pageHeight)
  const marginBottom = Math.min(finite(section.marginBottom, 1440), pageHeight)
  return { pageHeight, marginTop, marginBottom }
}

/** Ruler graduation per unit (twips): numbered majors, a taller mid tick and
 *  minor ticks; `perMajor` is the printed count per major (36 pt, 10 mm, 6 pi). */
const RULER_SCALES: Record<
  MeasurementUnit,
  { major: number; mid: number; minor: number; perMajor: number }
> = {
  in: { major: 1440, mid: 720, minor: 180, perMajor: 1 },
  cm: { major: 1440 / 2.54, mid: 720 / 2.54, minor: 360 / 2.54, perMajor: 1 },
  mm: { major: 1440 / 2.54, mid: 720 / 2.54, minor: 360 / 2.54, perMajor: 10 },
  pt: { major: 720, mid: 360, minor: 180, perMajor: 36 },
  pi: { major: 1440, mid: 720, minor: 240, perMajor: 6 },
}

export interface RulerTick {
  /** twips from the page's left/top edge */
  pos: number
  kind: 'num' | 'mid' | 'minor'
  label?: string
}

/** Word numbers the ruler from the text origin (left/top margin, or the cell's
 *  left edge) outward on both sides; the origin itself carries no number. */
export function rulerTicks(pageSpan: number, origin: number, unit: MeasurementUnit): RulerTick[] {
  const sc = RULER_SCALES[unit]
  const perMajor = Math.round(sc.major / sc.minor)
  const perMid = Math.round(sc.mid / sc.minor)
  const out: RulerTick[] = []
  const push = (k: number, pos: number) => {
    if (k % perMajor === 0)
      out.push({ pos, kind: 'num', label: String((k / perMajor) * sc.perMajor) })
    else out.push({ pos, kind: k % perMid === 0 ? 'mid' : 'minor' })
  }
  for (let k = 1; origin + k * sc.minor <= pageSpan + 0.5; k++) push(k, origin + k * sc.minor)
  for (let k = 1; origin - k * sc.minor >= -0.5; k++) push(k, origin - k * sc.minor)
  return out
}

/** Word tab-stop snap grid: nearest 60 twips (~0.04in). */
export function snapTabTwips(posTwips: number): number {
  if (!Number.isFinite(posTwips)) return 0
  return Math.round(posTwips / RULER_SNAP_TWIPS) * RULER_SNAP_TWIPS
}

export function snapIndentTwips(posTwips: number, snap = true): number {
  if (!Number.isFinite(posTwips)) return 0
  return snap ? Math.round(posTwips / INDENT_SNAP_TWIPS) * INDENT_SNAP_TWIPS : Math.round(posTwips)
}

/** A `clear` stop cancels an inherited stop — it marks no position, so the
    ruler renders nothing for it (write-back still carries it). Exported for tests. */
export function isRenderableTabStop(stop: TabStop): boolean {
  return stop.val !== 'clear'
}

/** A ruler edit makes the whole set direct (Word writes style-inherited stops
    out too). An inherited stop the user removed or moved needs a `clear` at its
    old position, or the style chain puts it back on reopen. Exported for tests. */
export function directTabStops(original: TabStop[], edited: TabStop[]): TabStop[] {
  const clears = original
    .filter((s) => s.inherited && !edited.some((e) => e.pos === s.pos))
    .map((s): TabStop => ({ pos: s.pos, val: 'clear' }))
  return [...edited.map(({ inherited: _inherited, ...s }) => s), ...clears].sort(
    (a, b) => a.pos - b.pos,
  )
}

/**
 * Stable identity per stop, carried across renders. The stop list is re-parsed
 * from the paragraph attributes on every render, so neither the array nor its
 * objects survive, and a marker's position in the list is not an identity
 * either: a nudge that re-sorts `stops` moves it to another index. Stops that
 * kept their position keep their id; the rest are aligned to the still
 * unclaimed ids, so a stop that crossed a neighbour follows its own marker
 * instead of the index it used to sit at. A stop with no id left to inherit is
 * given a minted one rather than one derived from its index: a deleted stop
 * takes its index out of the list, so the next added stop would land on the
 * key a live marker still holds. Exported for tests.
 */
export function stableStopIds(prev: TabStop[], prevIds: string[], next: TabStop[]): string[] {
  const taken = new Set<number>()
  // every id handed out below, so no two stops in one list can share a key
  const used = new Set<string>()
  const out: string[] = new Array(next.length)
  const claim = (index: number, want: (s: TabStop) => boolean): void => {
    for (let i = 0; i < prev.length; i++) {
      const id = prevIds[i]
      if (taken.has(i) || id === undefined || used.has(id)) continue
      if (want(prev[i]!)) {
        taken.add(i)
        used.add(id)
        out[index] = id
        return
      }
    }
  }
  // a stop that did not move keeps its marker
  next.forEach((stop, i) => claim(i, (p) => p.pos === stop.pos && p.val === stop.val))
  // the moved ones take the ids of the stops they passed, in order
  let cursor = 0
  next.forEach((stop, i) => {
    if (out[i] !== undefined) return
    while (cursor < prev.length && taken.has(cursor)) cursor++
    const inherited = prevIds[cursor]
    if (cursor < prev.length && inherited !== undefined && !used.has(inherited)) {
      taken.add(cursor)
      used.add(inherited)
      out[i] = inherited
      cursor++
      return
    }
    // nothing left to inherit: mint the first id no marker is holding, and one
    // the previous list was not using either, so a re-added stop stays distinct
    let n = 0
    while (used.has(`s${n}`) || prevIds.includes(`s${n}`)) n++
    const minted = `s${n}`
    out[i] = minted
    used.add(minted)
  })
  return out
}

/** Paragraph indents in twips, w:ind semantics: negative firstLine = hanging. */
export interface ParagraphIndents {
  left: number
  right: number
  firstLine: number
}

/** The column the indents are measured from: the page body, or the cell the caret is in. */
export interface BodyBounds {
  left: number
  right: number
  inCell: boolean
}

export type IndentMarker = 'firstLine' | 'hanging' | 'left' | 'right'

export interface IndentAttrs {
  indentLeft?: number
  indentRight?: number
  indentFirstLine?: number
}

/** Absolute marker positions (twips from the page's left edge). */
export function indentMarkerPositions(
  ind: ParagraphIndents,
  body: BodyBounds,
): Record<IndentMarker, number> {
  return {
    firstLine: body.left + ind.left + ind.firstLine,
    hanging: body.left + ind.left,
    left: body.left + ind.left,
    right: body.right - ind.right,
  }
}

/**
 * Word's marker semantics: first-line moves only the first line, hanging moves
 * the wrapped lines while the first line stays put, the box moves both, right
 * moves the right edge. `abs` is the snapped target position of the dragged
 * marker; markers never cross each other or leave the page.
 */
export function applyIndentDrag(
  marker: IndentMarker,
  ind: ParagraphIndents,
  abs: number,
  body: BodyBounds,
  pageWidth: number,
): { indents: ParagraphIndents; attrs: IndentAttrs } {
  const pos = indentMarkerPositions(ind, body)
  const clamp = (v: number, lo: number, hi: number) => Math.min(Math.max(v, lo), hi)
  if (marker === 'right') {
    const right = clamp(abs, Math.max(pos.firstLine, pos.hanging) + INDENT_SNAP_TWIPS, pageWidth)
    const indentRight = body.right - right
    return { indents: { ...ind, right: indentRight }, attrs: { indentRight } }
  }
  const hi = pos.right - INDENT_SNAP_TWIPS
  if (marker === 'firstLine') {
    const indentFirstLine = clamp(abs, 0, hi) - body.left - ind.left
    return { indents: { ...ind, firstLine: indentFirstLine }, attrs: { indentFirstLine } }
  }
  if (marker === 'hanging') {
    const indentLeft = clamp(abs, 0, hi) - body.left
    const indentFirstLine = pos.firstLine - body.left - indentLeft
    return {
      indents: { ...ind, left: indentLeft, firstLine: indentFirstLine },
      attrs: { indentLeft, indentFirstLine },
    }
  }
  // the first-line marker rides along with the box, so it bounds the box too
  const lo = Math.max(0, -ind.firstLine)
  const indentLeft = clamp(abs, lo, Math.max(lo, Math.min(hi, hi - ind.firstLine))) - body.left
  return { indents: { ...ind, left: indentLeft }, attrs: { indentLeft } }
}

/** Margin drag target for one side, keeping at least MIN_BODY_TWIPS of body. */
export function clampMarginDrag(
  side: 'left' | 'right',
  abs: number,
  dims: Pick<RulerDims, 'pageWidth' | 'marginLeft' | 'marginRight'>,
): number {
  if (side === 'left') {
    const max = dims.pageWidth - dims.marginRight - MIN_BODY_TWIPS
    return Math.min(Math.max(abs, 0), Math.max(max, 0))
  }
  const min = dims.marginLeft + MIN_BODY_TWIPS
  return dims.pageWidth - Math.max(Math.min(abs, dims.pageWidth), Math.min(min, dims.pageWidth))
}

/** CSS length (computed px, or a custom property in pt/in/px) to twips. */
export function cssLengthToTwips(value: string | null | undefined): number | null {
  const m = /^\s*(-?[\d.]+)\s*(px|pt|in|cm|mm)?\s*$/.exec(value ?? '')
  if (!m) return null
  const n = Number(m[1])
  if (!Number.isFinite(n)) return null
  switch (m[2]) {
    case 'pt':
      return Math.round(n * 20)
    case 'in':
      return Math.round(n * 1440)
    case 'cm':
      return Math.round((n / 2.54) * 1440)
    case 'mm':
      return Math.round((n / 25.4) * 1440)
    default:
      return Math.round(n * 15)
  }
}

export const paraAttrsOf = (editor: Editor): Record<string, unknown> =>
  editor.isActive('docHeading')
    ? editor.getAttributes('docHeading')
    : editor.isActive('docListItem')
      ? editor.getAttributes('docListItem')
      : editor.getAttributes('docParagraph')

/** Read tab stops from focused paragraph. rel stops mirror w:ptab (percent positions):
 *  not draggable ruler stops, but every write-back must carry them. */
export function readParagraphTabStops(editor: Editor | null): {
  stops: TabStop[]
  relStops: TabStop[]
} {
  if (!editor) return { stops: [], relStops: [] }
  const raw = paraAttrsOf(editor)?.tabStops as string | null
  if (!raw) return { stops: [], relStops: [] }
  try {
    const parsed = JSON.parse(raw)
    if (!Array.isArray(parsed)) return { stops: [], relStops: [] }
    return {
      stops: parsed.filter((s) => !s.rel),
      relStops: parsed.filter((s) => s.rel),
    }
  } catch {
    return { stops: [], relStops: [] }
  }
}

const caretParagraphDom = (editor: Editor): HTMLElement | null => {
  const $from = editor.state?.selection?.$from
  if (!$from || $from.depth < 1) return null
  const dom = editor.view?.nodeDOM($from.before())
  if (dom instanceof HTMLElement) return dom
  try {
    const target = editor.view?.domAtPos($from.pos)?.node
    const el = target instanceof HTMLElement ? target : target?.parentElement
    return el?.closest('p, .doc-li, h1, h2, h3, h4, h5, h6, [data-style], .ProseMirror > *') ?? null
  } catch {
    return null
  }
}

/**
 * Word's ruler shows the effective indent: a direct w:ind value when the
 * paragraph has one, else what the style or numbering level lays out (read
 * back from the rendered paragraph so list geometry and style CSS agree).
 */
function paragraphIndents(editor: Editor): ParagraphIndents {
  const attrs = paraAttrsOf(editor)
  const num = (v: unknown): number | null =>
    typeof v === 'number' && Number.isFinite(v) ? v : null
  let left = num(attrs.indentLeft)
  let right = num(attrs.indentRight)
  let firstLine = num(attrs.indentFirstLine)
  if (left === null || right === null || firstLine === null) {
    const el = caretParagraphDom(editor)
    const cs = el ? getComputedStyle(el) : null
    const isList = editor.isActive('docListItem')
    if (cs) {
      if (left === null) {
        const ms = cssLengthToTwips(cs.marginInlineStart) ?? cssLengthToTwips(cs.marginLeft)
        const ps = isList
          ? (cssLengthToTwips(cs.paddingInlineStart) ?? cssLengthToTwips(cs.paddingLeft) ?? 0)
          : 0
        left = (ms ?? 0) + ps
      }
      if (right === null) {
        right = cssLengthToTwips(cs.marginInlineEnd) ?? cssLengthToTwips(cs.marginRight) ?? 0
      }
      if (firstLine === null) {
        const textIndent = cssLengthToTwips(cs.textIndent) ?? 0
        if (isList && textIndent <= 0) {
          const hang =
            cssLengthToTwips(cs.getPropertyValue('--li-hang')) ??
            cssLengthToTwips(cs.getPropertyValue('--style-li-hang')) ??
            360
          firstLine = -hang
        } else firstLine = textIndent
      }
    }
  }
  return { left: left ?? 0, right: right ?? 0, firstLine: firstLine ?? 0 }
}

/** In a table Word measures indents from the cell; the cell's content box is
 *  read from the page so the markers line up whatever the zoom. */
export function bodyBounds(editor: Editor | null, dims: RulerDims): BodyBounds {
  const margins: BodyBounds = {
    left: dims.marginLeft,
    right: dims.pageWidth - dims.marginRight,
    inCell: false,
  }
  const $from = editor?.state?.selection?.$from
  if (!$from || !editor) return margins
  for (let d = $from.depth; d > 0; d--) {
    const name = $from.node(d).type.name
    if (name !== 'docTableCell' && name !== 'docTableHeader') continue
    const cell = editor.view?.nodeDOM($from.before(d))
    const page = cell instanceof HTMLElement ? cell.closest('.doc-page') : null
    if (!(cell instanceof HTMLElement) || !(page instanceof HTMLElement))
      return { ...margins, inCell: true }
    const pageRect = page.getBoundingClientRect()
    if (!(pageRect.width > 0)) return { ...margins, inCell: true }
    const cellRect = cell.getBoundingClientRect()
    const cs = getComputedStyle(cell)
    const scale = dims.pageWidth / pageRect.width
    // computed lengths are unzoomed CSS px, the rects are zoomed viewport px
    const zoom = page.offsetWidth > 0 ? pageRect.width / page.offsetWidth : 1
    const edge = (pad: string, border: string) =>
      ((parseFloat(pad) || 0) + (parseFloat(border) || 0)) * zoom
    const padL = edge(cs.paddingLeft, cs.borderLeftWidth)
    const padR = edge(cs.paddingRight, cs.borderRightWidth)
    return {
      left: Math.round((cellRect.left + padL - pageRect.left) * scale),
      right: Math.round((cellRect.right - padR - pageRect.left) * scale),
      inCell: true,
    }
  }
  return margins
}

/** Dotted guide down the page while a marker is dragged (Word). */
function dragGuide(rulerRect: DOMRect) {
  const el = document.createElement('div')
  el.className = 'ruler-drag-guide'
  el.style.top = `${rulerRect.bottom}px`
  el.style.height = `${Math.max(0, window.innerHeight - rulerRect.bottom)}px`
  document.body.appendChild(el)
  return {
    moveTo(clientX: number) {
      el.style.left = `${clientX}px`
    },
    remove() {
      el.remove()
    },
  }
}

const INDENT_MARKER_KEYS: Record<IndentMarker, StringKey> = {
  firstLine: 'appRulerFirstLineIndent',
  hanging: 'appRulerHangingIndent',
  left: 'appRulerLeftIndent',
  right: 'appRulerRightIndent',
}

/** Determine whether pointer coordinates are considered outside the ruler area for tab stop deletion.
 *  Word deletes a tab stop when dragged outside the ruler bar (vertically or horizontally into margins). */
export function isOutsideRuler(
  coords: { clientX: number; clientY: number },
  rect: { left: number; right: number; top: number; bottom: number; width: number },
  dims: Pick<RulerDims, 'pageWidth' | 'marginLeft' | 'marginRight'>,
): boolean {
  // Dragged above or below the ruler bar (allowing 10px above, 16px below tolerance)
  if (coords.clientY < rect.top - 10 || coords.clientY > rect.bottom + 16) {
    return true
  }
  // Dragged outside the ruler left or right bounds
  if (coords.clientX < rect.left || coords.clientX > rect.right) {
    return true
  }
  // Margin zones: outside page printable content area
  if (rect.width > 0) {
    const x = coords.clientX - rect.left
    const posTwips = Math.round((x / rect.width) * dims.pageWidth)
    if (posTwips < dims.marginLeft || posTwips > dims.pageWidth - dims.marginRight) {
      return true
    }
  }
  return false
}

/** Crisp SVG glyph for MS Word tab stop types (used in selector button and markers). */
export function TabGlyph({ val, size = 10 }: { val: TabStop['val']; size?: number }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 12 12"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.6}
      strokeLinecap="square"
      strokeLinejoin="miter"
      aria-hidden="true"
    >
      {val === 'left' && <path d="M3 2.5V9.5H9.5" />}
      {val === 'center' && <path d="M6 2.5V9.5M2.2 9.5H9.8" />}
      {val === 'right' && <path d="M9 2.5V9.5H2.5" />}
      {val === 'decimal' && (
        <>
          <path d="M5.5 2.5V9.5M2 9.5H9" />
          <circle cx="8.8" cy="6" r="1.15" fill="currentColor" stroke="none" />
        </>
      )}
      {val === 'bar' && <path d="M6 2V10" />}
    </svg>
  )
}

function IndentGlyph({ marker }: { marker: IndentMarker }) {
  if (marker === 'left') {
    return (
      <svg width={9} height={5} viewBox="0 0 9 5" aria-hidden="true">
        <rect
          x={0.75}
          y={0.75}
          width={7.5}
          height={3.5}
          rx={0.5}
          fill="var(--docs-ruler-marker-fill)"
          stroke="var(--docs-ruler-marker-stroke)"
          strokeWidth={1}
        />
      </svg>
    )
  }
  if (marker === 'firstLine') {
    return (
      <svg width={9} height={7} viewBox="0 0 9 7" aria-hidden="true">
        <polygon
          points="0.8,0.8 8.2,0.8 8.2,3.4 4.5,6.3 0.8,3.4"
          fill="var(--docs-ruler-marker-fill)"
          stroke="var(--docs-ruler-marker-stroke)"
          strokeWidth={1}
          strokeLinejoin="round"
        />
      </svg>
    )
  }
  return (
    <svg width={9} height={7} viewBox="0 0 9 7" aria-hidden="true">
      <polygon
        points="4.5,0.7 8.2,3.6 8.2,6.2 0.8,6.2 0.8,3.6"
        fill="var(--docs-ruler-marker-fill)"
        stroke="var(--docs-ruler-marker-stroke)"
        strokeWidth={1}
        strokeLinejoin="round"
      />
    </svg>
  )
}

/** Horizontal ruler above the page: unit graduation from the text origin,
 *  gray margin zones, tab stops, indent and margin markers. */
export function Ruler({
  section,
  editor,
  zoom = 100,
  pinLeftPx = 0,
  onTabStopsChange,
  onIndentsChange,
  onMarginsChange,
  onOpenTabsDialog,
}: {
  section: SectionSettings
  editor: Editor | null
  zoom?: number
  /** Screen px clipped on the left when the page scrolls past the viewport left edge. */
  pinLeftPx?: number
  onTabStopsChange: (stops: TabStop[] | null) => void
  onIndentsChange?: (attrs: IndentAttrs) => void
  onMarginsChange?: (margins: { left: number; right: number }) => void
  onOpenTabsDialog?: (stop?: TabStop) => void
}) {
  const dims = rulerDims(section)
  const measure = useMeasurement()
  const zoomFactor = Number.isFinite(zoom) && zoom > 0 ? zoom / 100 : 1
  const toPx = (twips: number) => twipsToPx(twips) * zoomFactor
  const width = toPx(dims.pageWidth)
  const marginLeft = toPx(dims.marginLeft)
  const marginRight = toPx(dims.marginRight)

  // Tab stop type cycling (Word: click ruler button to cycle L/C/R/Decimal/Bar)
  const [nextTabType, setNextTabType] = useState<TabStop['val']>('left')
  const TAB_TYPE_CYCLE: TabStop['val'][] = ['left', 'center', 'right', 'decimal', 'bar']
  const TAB_TYPE_NAME_KEYS: Record<TabStop['val'], StringKey> = {
    left: 'appTabLeft',
    center: 'appTabCenter',
    right: 'appTabRight',
    decimal: 'appTabDecimal',
    bar: 'appTabBar',
    clear: 'appTabClear',
  }

  const { stops, relStops } = readParagraphTabStops(editor)
  // markers are keyed by stop identity, not by list position, so a nudge that
  // re-sorts the list moves the marker with its stop
  const stopIdsRef = useRef<{ stops: TabStop[]; ids: string[] }>({ stops: [], ids: [] })
  const stopIds = stableStopIds(stopIdsRef.current.stops, stopIdsRef.current.ids, stops)
  stopIdsRef.current = { stops, ids: stopIds }
  const withRel = (edited: TabStop[]): TabStop[] | null => {
    const direct = directTabStops(stops, edited)
    return direct.length > 0 || relStops.length > 0 ? [...direct, ...relStops] : null
  }

  const indents = editor ? paragraphIndents(editor) : { left: 0, right: 0, firstLine: 0 }
  const body = bodyBounds(editor, dims)
  const markerPos = indentMarkerPositions(indents, body)
  const ticks = rulerTicks(dims.pageWidth, body.left, measure.unit)

  // Drag state
  const dragRef = useRef<{
    stopIndex: number
    startX: number
    startY: number
    origPos: number
  } | null>(null)

  const clampPx = (twips: number) => Math.min(Math.max(toPx(twips), 0), width)

  // Click on ruler: add tab stop at position (relative to text origin body.left), skip margin zones
  const handleRulerClick = (e: ReactMouseEvent<HTMLDivElement>) => {
    if (!(width > 0) || !(dims.pageWidth > 0)) return
    const rect = (e.currentTarget as HTMLElement).getBoundingClientRect()
    if (!(rect.width > 0)) return
    const x = e.clientX - rect.left
    const absTwips = Math.round((x / rect.width) * dims.pageWidth)
    if (absTwips < dims.marginLeft || absTwips > dims.pageWidth - dims.marginRight) return
    const stopPos = snapTabTwips(absTwips - body.left)
    const existing = stops.filter((s) => Math.abs(s.pos - stopPos) > 60)
    const newStop: TabStop = { pos: stopPos, val: nextTabType }
    const newStops = [...existing, newStop].sort((a, b) => a.pos - b.pos)
    onTabStopsChange(withRel(newStops))
  }

  // Drag tab stop to new position or drop outside to delete (Word)
  const handleTabMouseDown = (
    e: ReactMouseEvent<HTMLSpanElement> | ReactPointerEvent<HTMLSpanElement>,
    stopIndex: number,
  ) => {
    e.stopPropagation()
    e.preventDefault()
    const ruler = (e.currentTarget as HTMLElement).closest('.ruler') as HTMLElement | null
    if (!ruler) return
    const rect = ruler.getBoundingClientRect()
    if (!(rect.width > 0)) return
    const stop = stops[stopIndex]
    if (!stop) return
    dragRef.current = { stopIndex, startX: e.clientX, startY: e.clientY, origPos: stop.pos }
    let moved = false

    const guide = dragGuide(rect)
    const marker = ruler.querySelector(`[data-ruler-stop="${stopIndex}"]`) as HTMLElement | null

    const cleanup = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      window.removeEventListener('pointercancel', onCancel)
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
      window.removeEventListener('keydown', onKeyDown)
      guide.remove()
      if (marker) {
        marker.style.opacity = '1'
      }
    }

    const onMove = (ev: MouseEvent | PointerEvent) => {
      if (!dragRef.current) return
      if (
        Math.abs(ev.clientX - dragRef.current.startX) > 2 ||
        Math.abs(ev.clientY - dragRef.current.startY) > 2
      ) {
        moved = true
      }
      const currentRect = ruler.getBoundingClientRect()
      if (!(currentRect.width > 0)) return
      const x = ev.clientX - currentRect.left
      const absTwips = Math.round((x / currentRect.width) * dims.pageWidth)
      const snappedRel = snapTabTwips(absTwips - body.left)
      const displayAbs = body.left + snappedRel
      const outside = isOutsideRuler(
        { clientX: ev.clientX, clientY: ev.clientY },
        currentRect,
        dims,
      )

      if (marker) {
        marker.style.left = `${clampPx(displayAbs)}px`
        marker.style.opacity = outside ? '0.35' : '1'
      }
      if (outside) {
        guide.moveTo(-9999)
      } else {
        const twipsPerPx = dims.pageWidth / currentRect.width
        guide.moveTo(currentRect.left + displayAbs / twipsPerPx)
      }
    }

    const onUp = (ev: MouseEvent | PointerEvent) => {
      cleanup()
      if (!dragRef.current) return
      const currentRect = ruler.getBoundingClientRect()
      const x = ev.clientX - currentRect.left
      const absTwips =
        currentRect.width > 0 ? Math.round((x / currentRect.width) * dims.pageWidth) : 0
      const outside = isOutsideRuler(
        { clientX: ev.clientX, clientY: ev.clientY },
        currentRect,
        dims,
      )

      if (!moved && !outside) {
        if (marker) marker.style.left = `${clampPx(body.left + dragRef.current.origPos)}px`
        dragRef.current = null
        return
      }

      if (outside) {
        // drop outside ruler bounds: delete the stop
        const newStops = stops.filter((_, i) => i !== dragRef.current!.stopIndex)
        onTabStopsChange(withRel(newStops))
      } else {
        // drop inside ruler: update the stop position (relative to body.left)
        const snappedRel = snapTabTwips(absTwips - body.left)
        const newStops = stops
          .map((s, i) => (i === dragRef.current!.stopIndex ? { ...s, pos: snappedRel } : s))
          .sort((a, b) => a.pos - b.pos)
        onTabStopsChange(withRel(newStops))
      }
      dragRef.current = null
    }

    const onCancel = () => {
      cleanup()
      if (marker && dragRef.current) {
        marker.style.left = `${clampPx(body.left + dragRef.current.origPos)}px`
      }
      dragRef.current = null
    }

    const onKeyDown = (ke: KeyboardEvent) => {
      if (ke.key === 'Escape') {
        cleanup()
        if (marker && dragRef.current) {
          marker.style.left = `${clampPx(body.left + dragRef.current.origPos)}px`
        }
        dragRef.current = null
      }
    }

    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
    window.addEventListener('pointercancel', onCancel)
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
    window.addEventListener('keydown', onKeyDown)
  }

  // Indent and margin markers: the ruler scales with zoom, so pointer deltas
  // map through its on-screen width. Live feedback is a guide line plus the
  // marker itself; the document changes once, on release.
  const startMarkerDrag = (
    e: ReactMouseEvent<HTMLElement> | ReactPointerEvent<HTMLElement>,
    origAbs: number,
    onMove: (abs: number) => void,
    onDrop: (abs: number) => void,
  ) => {
    e.stopPropagation()
    e.preventDefault()
    const ruler = (e.currentTarget as HTMLElement).closest('.ruler') as HTMLElement
    const rect = ruler.getBoundingClientRect()
    if (!(rect.width > 0)) return
    const twipsPerPx = dims.pageWidth / rect.width
    const startX = e.clientX
    const guide = dragGuide(rect)
    // a plain click leaves an off-grid marker alone: only a moved pointer snaps
    const absAt = (ev: MouseEvent | PointerEvent) => {
      const currentRect = ruler.getBoundingClientRect()
      const currentTwipsPerPx =
        currentRect.width > 0 ? dims.pageWidth / currentRect.width : twipsPerPx
      return ev.clientX === startX
        ? origAbs
        : snapIndentTwips(origAbs + (ev.clientX - startX) * currentTwipsPerPx, !ev.altKey)
    }

    const cleanup = () => {
      window.removeEventListener('pointermove', onMouseMove)
      window.removeEventListener('pointerup', onMouseUp)
      window.removeEventListener('pointercancel', onCancel)
      window.removeEventListener('mousemove', onMouseMove)
      window.removeEventListener('mouseup', onMouseUp)
      window.removeEventListener('keydown', onKeyDown)
      guide.remove()
    }

    const onCancel = () => {
      cleanup()
      onMove(origAbs)
    }

    const onKeyDown = (ke: KeyboardEvent) => {
      if (ke.key === 'Escape') {
        cleanup()
        onMove(origAbs)
      }
    }

    const onMouseMove = (ev: MouseEvent | PointerEvent) => {
      const abs = absAt(ev)
      onMove(abs)
      const currentRect = ruler.getBoundingClientRect()
      const currentTwipsPerPx =
        currentRect.width > 0 ? dims.pageWidth / currentRect.width : twipsPerPx
      guide.moveTo(currentRect.left + abs / currentTwipsPerPx)
    }
    const onMouseUp = (ev: MouseEvent | PointerEvent) => {
      cleanup()
      const abs = absAt(ev)
      if (abs !== origAbs) onDrop(abs)
      else onMove(origAbs)
    }
    guide.moveTo(rect.left + origAbs / twipsPerPx)
    window.addEventListener('pointermove', onMouseMove)
    window.addEventListener('pointerup', onMouseUp)
    window.addEventListener('pointercancel', onCancel)
    window.addEventListener('mousemove', onMouseMove)
    window.addEventListener('mouseup', onMouseUp)
    window.addEventListener('keydown', onKeyDown)
  }

  const markerRefs = useRef<Partial<Record<IndentMarker, HTMLElement | null>>>({})
  const placeMarkers = (pos: Record<IndentMarker, number>) => {
    for (const k of Object.keys(pos) as IndentMarker[]) {
      const el = markerRefs.current[k]
      if (el) el.style.left = `${toPx(pos[k])}px`
    }
  }

  const handleIndentMouseDown = (
    e: ReactMouseEvent<HTMLElement> | ReactPointerEvent<HTMLElement>,
    marker: IndentMarker,
  ) => {
    if (!onIndentsChange) return
    const preview = (abs: number) =>
      applyIndentDrag(marker, indents, abs, body, dims.pageWidth).indents
    startMarkerDrag(
      e,
      markerPos[marker],
      (abs) => placeMarkers(indentMarkerPositions(preview(abs), body)),
      (abs) => onIndentsChange(applyIndentDrag(marker, indents, abs, body, dims.pageWidth).attrs),
    )
  }

  const handleIndentKeyDown = (e: ReactKeyboardEvent<HTMLElement>, marker: IndentMarker) => {
    if (!onIndentsChange || (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight')) return
    e.preventDefault()
    const delta = (e.key === 'ArrowRight' ? 1 : -1) * (e.shiftKey ? 720 : INDENT_SNAP_TWIPS)
    const abs = snapIndentTwips(markerPos[marker] + delta)
    onIndentsChange(applyIndentDrag(marker, indents, abs, body, dims.pageWidth).attrs)
  }

  const zoneRefs = useRef<{ left: HTMLElement | null; right: HTMLElement | null }>({
    left: null,
    right: null,
  })
  const handleRefs = useRef<{ left: HTMLElement | null; right: HTMLElement | null }>({
    left: null,
    right: null,
  })
  const marginAbs = (side: 'left' | 'right', value: number) =>
    side === 'left' ? value : dims.pageWidth - value
  const handleMarginMouseDown = (
    e: ReactMouseEvent<HTMLElement> | ReactPointerEvent<HTMLElement>,
    side: 'left' | 'right',
  ) => {
    if (!onMarginsChange) return
    const orig = side === 'left' ? dims.marginLeft : dims.marginRight
    const marginAt = (abs: number) => clampMarginDrag(side, abs, dims)
    startMarkerDrag(
      e,
      marginAbs(side, orig),
      (abs) => {
        const m = marginAt(abs)
        const zone = zoneRefs.current[side]
        const handle = handleRefs.current[side]
        if (side === 'left') {
          if (zone) zone.style.width = `${toPx(m)}px`
          if (handle) handle.style.left = `${toPx(m)}px`
        } else {
          if (zone) {
            zone.style.left = `${width - toPx(m)}px`
            zone.style.width = `${toPx(m)}px`
          }
          if (handle) handle.style.left = `${width - toPx(m)}px`
        }
      },
      (abs) => {
        const m = marginAt(abs)
        if (m === orig) return
        onMarginsChange({
          left: side === 'left' ? m : dims.marginLeft,
          right: side === 'right' ? m : dims.marginRight,
        })
      },
    )
  }

  const handleMarginKeyDown = (e: ReactKeyboardEvent<HTMLElement>, side: 'left' | 'right') => {
    if (!onMarginsChange || (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight')) return
    e.preventDefault()
    const orig = side === 'left' ? dims.marginLeft : dims.marginRight
    const delta = (e.key === 'ArrowRight' ? 1 : -1) * (e.shiftKey ? 720 : INDENT_SNAP_TWIPS)
    const m = clampMarginDrag(side, snapIndentTwips(marginAbs(side, orig) + delta), dims)
    if (m === orig) return
    onMarginsChange({
      left: side === 'left' ? m : dims.marginLeft,
      right: side === 'right' ? m : dims.marginRight,
    })
  }

  // Default tab stop markers (light gray) when no custom stops mark a position
  const gridTwips = editor?.storage?.tabStops?.defaultTabStopTwips ?? DEFAULT_TAB_TWIPS
  const defaultStops: number[] = []
  if (!stops.some(isRenderableTabStop) && gridTwips > 0) {
    const contentWidth = dims.pageWidth - dims.marginLeft - dims.marginRight
    for (let pos = gridTwips; pos < contentWidth; pos += gridTwips) {
      defaultStops.push(dims.marginLeft + pos)
    }
  }

  // Keyboard: arrows nudge the focused stop on the snap grid, Delete removes it.
  // The target is resolved from the marker's own id, not from the index this
  // render handed the handler: nudging across a neighbour re-sorts `stops`, and
  // the index then names a different stop, so the next arrow moved the wrong
  // marker (and the marker's own node was replaced under the focused element).
  const handleStopKeyDown = (e: ReactKeyboardEvent<HTMLSpanElement>, stopId: string) => {
    const stopIndex = stopIds.indexOf(stopId)
    const stop = stopIndex === -1 ? undefined : stops[stopIndex]
    if (!stop) return
    if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
      e.preventDefault()
      const delta = (e.key === 'ArrowRight' ? 1 : -1) * (e.shiftKey ? 720 : 60)
      const pos = Math.min(
        Math.max(snapTabTwips(stop.pos + delta), -body.left),
        dims.pageWidth - body.left,
      )
      const newStops = stops
        .map((s, i) => (i === stopIndex ? { ...s, pos } : s))
        .sort((a, b) => a.pos - b.pos)
      onTabStopsChange(withRel(newStops))
    } else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault()
      onTabStopsChange(withRel(stops.filter((_, i) => i !== stopIndex)))
    }
  }

  const stopLabel = (stop: TabStop): string =>
    t('appTabStopTitle', {
      type: t(TAB_TYPE_NAME_KEYS[stop.val]),
      pos: measure.format(stop.pos),
    }) + (stop.leader ? t('appTabLeader', { leader: stop.leader }) : '')

  const indentMarker = (marker: IndentMarker) => (
    <span
      key={marker}
      ref={(el) => {
        markerRefs.current[marker] = el
      }}
      className={`ruler-ind ruler-ind-${marker}`}
      style={{ left: clampPx(markerPos[marker]) }}
      data-tip={t(INDENT_MARKER_KEYS[marker])}
      role="slider"
      tabIndex={0}
      aria-label={t(INDENT_MARKER_KEYS[marker])}
      aria-valuemin={0}
      aria-valuemax={dims.pageWidth}
      aria-valuenow={Math.round(markerPos[marker])}
      onMouseDown={(e) => handleIndentMouseDown(e, marker)}
      onPointerDown={(e) => handleIndentMouseDown(e, marker)}
      onKeyDown={(e) => handleIndentKeyDown(e, marker)}
      onClick={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
    >
      <IndentGlyph marker={marker} />
    </span>
  )
  const marginHandle = (side: 'left' | 'right') => (
    <span
      ref={(el) => {
        handleRefs.current[side] = el
      }}
      className="ruler-margin-handle"
      data-side={side}
      style={{ left: side === 'left' ? marginLeft : width - marginRight }}
      role="slider"
      tabIndex={0}
      aria-label={t(side === 'left' ? 'appRulerLeftMargin' : 'appRulerRightMargin')}
      aria-valuemin={0}
      aria-valuemax={dims.pageWidth}
      aria-valuenow={side === 'left' ? dims.marginLeft : dims.marginRight}
      onMouseDown={(e) => handleMarginMouseDown(e, side)}
      onPointerDown={(e) => handleMarginMouseDown(e, side)}
      onKeyDown={(e) => handleMarginKeyDown(e, side)}
      onClick={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
    />
  )

  return (
    <div
      className="ruler"
      role="group"
      aria-label={t('appRulerLabel')}
      style={{
        width,
        ...(pinLeftPx > 0
          ? ({ '--ruler-pin-left': `${pinLeftPx}px` } as Record<string, string | number>)
          : {}),
      }}
      onMouseDown={(e) => e.preventDefault()}
      onClick={handleRulerClick}
    >
      {/* Tab type selector button at far left */}
      <button
        type="button"
        className="ruler-tab-type"
        data-tab-type={nextTabType}
        aria-label={t('appTabTypeTip', { type: t(TAB_TYPE_NAME_KEYS[nextTabType]) })}
        data-tip={t('appTabTypeTip', { type: t(TAB_TYPE_NAME_KEYS[nextTabType]) })}
        onMouseDown={(e) => {
          e.preventDefault()
          e.stopPropagation()
        }}
        onClick={(e) => {
          e.stopPropagation()
          const idx = TAB_TYPE_CYCLE.indexOf(nextTabType)
          setNextTabType(TAB_TYPE_CYCLE[(idx + 1) % TAB_TYPE_CYCLE.length])
        }}
      >
        <TabGlyph val={nextTabType} size={11} />
      </button>

      <div className="ruler-track">
        <div
          className="ruler-zone"
          ref={(el) => {
            zoneRefs.current.left = el
          }}
          style={{ left: 0, width: marginLeft }}
        />
        <div
          className="ruler-zone"
          ref={(el) => {
            zoneRefs.current.right = el
          }}
          style={{ left: width - marginRight, width: marginRight }}
        />

        {ticks.map((tk) =>
          tk.kind === 'num' ? (
            <span key={tk.pos} className="ruler-num" style={{ left: snapDpr(toPx(tk.pos)) }}>
              {tk.label}
            </span>
          ) : (
            <span
              key={tk.pos}
              className={tk.kind === 'mid' ? 'ruler-tick ruler-tick-mid' : 'ruler-tick'}
              style={{ left: snapDpr(toPx(tk.pos)) }}
            />
          ),
        )}

        {/* Default tab stop guides (light, no interaction) */}
        {defaultStops.map((posTwips) => (
          <span
            key={`def-${posTwips}`}
            className="ruler-tab-default"
            style={{ left: snapDpr(toPx(posTwips)) }}
          />
        ))}

        {/* Custom tab stops (interactive). A `clear` stop cancels inherited
            stops at its position — it places no mark, so it renders nothing
            (returning null keeps data-ruler-stop indexes aligned with `stops`
            for drag handling) while write-back still preserves it. */}
        {stops.map((stop, i) =>
          !isRenderableTabStop(stop) ? null : (
            <span
              key={stopIds[i]}
              data-ruler-stop={i}
              className={`ruler-tab ruler-tab-${stop.val}`}
              style={{ left: clampPx(body.left + stop.pos) }}
              data-tip={stopLabel(stop)}
              role="slider"
              tabIndex={0}
              aria-label={stopLabel(stop)}
              aria-valuemin={-body.left}
              aria-valuemax={dims.pageWidth - body.left}
              aria-valuenow={Number.isFinite(stop.pos) ? stop.pos : 0}
              onMouseDown={(e) => handleTabMouseDown(e, i)}
              onPointerDown={(e) => handleTabMouseDown(e, i)}
              onClick={(e) => e.stopPropagation()}
              onDoubleClick={(e) => {
                e.stopPropagation()
                e.preventDefault()
                onOpenTabsDialog?.(stop)
              }}
              onKeyDown={(e) => handleStopKeyDown(e, stopIds[i]!)}
            >
              <TabGlyph val={stop.val} size={9} />
            </span>
          ),
        )}

        {/* Word: the margin boundary drags only when the pointer is exactly on
            it and the caret is in the body (a table cell shows column markers
            there instead); indent markers sit above and win the hit test. */}
        {onMarginsChange && !body.inCell && marginHandle('left')}
        {onMarginsChange && !body.inCell && marginHandle('right')}
        {onIndentsChange && (['firstLine', 'hanging', 'left', 'right'] as const).map(indentMarker)}
      </div>
    </div>
  )
}

export interface VerticalRulerPage {
  pageIndex: number
  /** Top of the page relative to the first page's top (screen px, scaled by zoom). */
  topPx: number
  section: SectionSettings
}

/** Vertical ruler pinned at the left edge of the editor viewport in Print Layout. */
export function VerticalRuler({
  pages,
  zoom = 100,
  viewportHeight,
  trackOffsetY = 0,
  viewportRef,
  trackRef,
  onDoubleClick,
}: {
  pages: VerticalRulerPage[]
  zoom?: number
  viewportHeight?: number
  trackOffsetY?: number
  viewportRef?: RefObject<HTMLDivElement | null>
  trackRef?: RefObject<HTMLDivElement | null>
  onDoubleClick?: () => void
}) {
  const { t: translate } = { t }
  const measure = useMeasurement()
  const zoomFactor = Number.isFinite(zoom) && zoom > 0 ? zoom / 100 : 1
  const toPx = (twips: number) => twipsToPx(twips) * zoomFactor

  return (
    <div
      ref={viewportRef}
      className="vruler-viewport"
      role="region"
      aria-label={translate('appRulerVerticalLabel')}
      style={viewportHeight !== undefined ? { height: viewportHeight } : undefined}
      onMouseDown={(e) => e.preventDefault()}
      onDoubleClick={(e) => {
        e.preventDefault()
        e.stopPropagation()
        onDoubleClick?.()
      }}
    >
      <div
        ref={trackRef}
        className="vruler-track"
        style={{ transform: `translate3d(0, ${trackOffsetY}px, 0)` }}
      >
        {pages.map((page) => {
          const vdims = verticalRulerDims(page.section)
          const height = toPx(vdims.pageHeight)
          const marginTop = toPx(vdims.marginTop)
          const marginBottom = toPx(vdims.marginBottom)
          const ticks = rulerTicks(vdims.pageHeight, vdims.marginTop, measure.unit)
          return (
            <div
              key={page.pageIndex}
              className="vruler-page"
              style={{ top: page.topPx, height }}
              onMouseDown={(e) => e.preventDefault()}
              onDoubleClick={(e) => {
                e.preventDefault()
                e.stopPropagation()
                onDoubleClick?.()
              }}
            >
              <div className="vruler-zone" style={{ top: 0, height: marginTop }} />
              <div className="vruler-zone" style={{ bottom: 0, height: marginBottom }} />
              {ticks.map((tk) =>
                tk.kind === 'num' ? (
                  <span key={tk.pos} className="vruler-num" style={{ top: snapDpr(toPx(tk.pos)) }}>
                    {tk.label}
                  </span>
                ) : (
                  <span
                    key={tk.pos}
                    className={tk.kind === 'mid' ? 'vruler-tick vruler-tick-mid' : 'vruler-tick'}
                    style={{ top: snapDpr(toPx(tk.pos)) }}
                  />
                ),
              )}
            </div>
          )
        })}
      </div>
    </div>
  )
}
