/**
 * Lossless in-app clipboard round-trip for images, embedded objects, inline
 * atoms, and rich tables.
 *
 * Rich payloads are serialized ONLY by `clipboardSerializer` during copy/cut
 * (never into the live editor DOM), avoiding RAM bloat on document load while
 * ensuring copy/paste preserves images, equations, charts, shapes/textboxes,
 * SmartArt, OLE objects, inline pictures, and table formatting.
 */
import {
  DOMSerializer,
  Fragment,
  Slice,
  type DOMOutputSpec,
  type Node as PmNode,
  type Schema,
} from '@tiptap/pm/model'
import type { Editor } from '@tiptap/core'
import type { EditorState } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { parseLazyMediaUrl } from '@dtoffice/docx-engine'
import { writePageLayout } from './clipboard-layout'
import { PERSISTABLE_IMAGE_URL } from './persistable-image'

const DEFAULT_MAX_PASTE_IMAGE_WIDTH_PX = 580

export const DT_CLIP_ATTR = 'data-dt-clip'
export const PROTECTED_PAYLOAD_ATTR = 'data-doc-protected-payload'
export const INLINE_IMAGE_PAYLOAD_ATTR = 'data-inline-image-payload'
export const INLINE_MATH_PAYLOAD_ATTR = 'data-inline-math-payload'
export const NODE_ATTRS_PAYLOAD_ATTR = 'data-dt-attrs'

const defaultDocSessionId: string =
  globalThis.crypto?.randomUUID?.() ??
  `default-${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`

let activeDocSessionId: string = defaultDocSessionId
let sessionRotateSeq = 0

export function setClipboardDocSession(sessionId: string): void {
  activeDocSessionId = sessionId || defaultDocSessionId
}

export function rotateClipboardDocSession(): string {
  activeDocSessionId = `${defaultDocSessionId}:r${++sessionRotateSeq}`
  return activeDocSessionId
}

export function getClipboardDocSession(): string {
  return activeDocSessionId
}

/** Allowed DocProtected attributes that may be restored from clipboard JSON. */
const PROTECTED_RESTORE_KEYS = new Set<string>([
  'docxIndex',
  'blockType',
  'styleId',
  'pageBreakBefore',
  'label',
  'previewText',
  'imageDataUrl',
  'oleProgId',
  'imageWidthPx',
  'imageHeightPx',
  'imageCrop',
  'imageEffects',
  'imageFillRect',
  'imageLeadingText',
  'imageLeadingFont',
  'imageLeadingExplicitSpaceWidthPx',
  'imageLeadingImplicitSpaceCount',
  'imageParagraphIndentLeft',
  'imageParagraphIndentRight',
  'imageParagraphIndentFirstLine',
  'imageParagraphSpaceBefore',
  'imageParagraphSpaceAfter',
  'imageParagraphSpaceBeforeAuto',
  'imageParagraphSpaceAfterAuto',
  'imageParagraphAdditiveSpacing',
  'imageParagraphLineTwips',
  'imageParagraphLineRule',
  'imageMarkFont',
  'imageMarkFontEastAsia',
  'imageMarkSizeHalfPoints',
  'imageEffectExtentTopPx',
  'imageEffectExtentBottomPx',
  'imageAlign',
  'imageIndentLeftTwips',
  'imageWrap',
  'imageBand',
  'imageWrapDistTopEmu',
  'imageWrapDistBottomEmu',
  'imageWrapDistLeftEmu',
  'imageWrapDistRightEmu',
  'imageZOrder',
  'imageOffsetXEmu',
  'imageAnchorLocked',
  'imagePosH',
  'imagePosV',
  'imageOffsetYEmu',
  'imageRelV',
  'imageRelH',
  'table',
  'fieldDisplay',
  'decorative',
  'ruleColorHex',
  'ruleThicknessPx',
  'ruleWidthPx',
  'brokenImage',
  'invisibleMarker',
  'anchorLine',
  'textboxes',
  'anchorSnapToGrid',
  'strayRuns',
  'strayStyleId',
  'strayIndent',
  'strayAlign',
  'strayList',
  'formulaDisplay',
  'chartDisplay',
  'diagramDisplay',
  'genXml',
  'genImage',
  'imageRotDeg',
  'imageFlipH',
  'imageFlipV',
  'imageBorder',
  'imageReplace',
  'genChart',
])

const INLINE_IMAGE_RESTORE_KEYS = new Set<string>([
  'dataUrl',
  'widthPx',
  'heightPx',
  'xml',
  'wrap',
  'offsetXEmu',
  'offsetYEmu',
  'relV',
  'relH',
  'posH',
  'posV',
  'wrapDistTopEmu',
  'wrapDistBottomEmu',
  'wrapDistLeftEmu',
  'wrapDistRightEmu',
  'border',
  'lineCenterV',
  'rotDeg',
  'flipH',
  'flipV',
  'layers',
  'rawRPr',
  'rule',
  'leadRule',
  'leadRuleFull',
])

const INLINE_MATH_RESTORE_KEYS = new Set<string>([
  'omml',
  'mathml',
  'latex',
  'text',
  'sizeHalfPoints',
  'display',
])

export const DOC_TABLE_RESTORE_KEYS = new Set<string>([
  'colWidthsPct',
  'widthPx',
  'widthPct',
  'cellMar',
  'cellSpacingTwips',
  'tblFill',
  'cellMarEdited',
  'borders',
  'tblAlign',
  'tblAutoFit',
  'tblAutoFitEdited',
  'tblFixedLayout',
  'tblDxaWidth',
  'tblOverWide',
  'indentTwips',
  'tblStyleId',
  'tblLook',
  'tblLookEdited',
  'bidiVisual',
  'tblCaption',
  'tblDescription',
  'tblAltEdited',
])

export const DOC_TABLE_ROW_RESTORE_KEYS = new Set<string>([
  'heightTwips',
  'heightRule',
  'repeatHeader',
  'repeatHeaderEdited',
  'cantSplit',
  'cantSplitEdited',
])

export const DOC_TABLE_CELL_RESTORE_KEYS = new Set<string>([
  'colspan',
  'rowspan',
  'colwidth',
  'fill',
  'borders',
  'vAlign',
  'cellMar',
  'cellMarExplicit',
  'textDirection',
  'noWrap',
  'gridGap',
])

export const DOC_CELL_BOXES_RESTORE_KEYS = new Set<string>(['boxes'])
export const DOC_NESTED_TABLE_RESTORE_KEYS = new Set<string>(['model'])
export const DOC_RUBY_RESTORE_KEYS = new Set<string>(['base', 'rt', 'xml'])
export const DOC_NOTE_REF_RESTORE_KEYS = new Set<string>(['kind', 'id', 'num', 'rawRPr'])
export const DOC_XE_MARK_RESTORE_KEYS = new Set<string>(['term'])

function parseJsonAttr(el: Element | null, attrName: string): Record<string, unknown> | null {
  if (!el) return null
  const raw = el.getAttribute(attrName)
  if (!raw) return null
  try {
    const parsed = JSON.parse(raw)
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed)
      ? (parsed as Record<string, unknown>)
      : null
  } catch {
    return null
  }
}

/** Parse an HTML attribute or CSS length string into positive CSS px; ignores %, auto, em, etc. */
function cssLengthToPx(raw: string | null | undefined, allowUnitless: boolean): number | null {
  if (!raw) return null
  const trimmed = raw.trim().toLowerCase()
  if (!trimmed || trimmed === 'auto' || trimmed.endsWith('%')) return null
  const m = /^([0-9]+(?:\.[0-9]+)?|\.[0-9]+)(px|pt|in|cm|mm)?$/.exec(trimmed)
  if (!m) return null
  const val = parseFloat(m[1])
  if (!Number.isFinite(val) || val <= 0) return null
  const unit = m[2]
  if (!unit) return allowUnitless ? val : null
  if (unit === 'px') return val
  if (unit === 'pt') return (val * 96) / 72
  if (unit === 'in') return val * 96
  if (unit === 'cm') return (val * 96) / 2.54
  if (unit === 'mm') return (val * 96) / 25.4
  return null
}

/** Extract a positive finite px dimension from metadata, HTML attribute, or inline CSS. */
export function positiveImgPx(
  metaVal: unknown,
  img: HTMLImageElement | null,
  dim: 'width' | 'height',
): number | null {
  if (typeof metaVal === 'number' && Number.isFinite(metaVal) && metaVal > 0) return metaVal
  if (!img) return null
  const dataKey = dim === 'width' ? 'data-w' : 'data-h'
  const dataVal = cssLengthToPx(img.getAttribute(dataKey), true)
  if (dataVal !== null) return dataVal
  const styleVal = cssLengthToPx(img.style?.[dim], false)
  if (styleVal !== null) return styleVal
  const attrVal = cssLengthToPx(img.getAttribute(dim), true)
  if (attrVal !== null) return attrVal
  const propVal = dim === 'width' ? img.width : img.height
  if (typeof propVal === 'number' && Number.isFinite(propVal) && propVal > 0) return propVal
  return null
}

/**
 * Parse a persistable raster image data URL (PNG/JPEG/JPG/GIF), normalizing
 * case, stripping base64 whitespace/newlines, and mapping image/jpg -> image/jpeg.
 */
export function parsePersistableDataUrl(dataUrl: string): {
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
  base64: string
  normalizedUrl: string
} | null {
  const m = /^data:(image\/(?:png|jpeg|jpg|gif));base64,(.+)$/is.exec(dataUrl.trim())
  if (!m) return null
  const rawMime = m[1].toLowerCase()
  const mime = (rawMime === 'image/jpg' ? 'image/jpeg' : rawMime) as
    'image/png' | 'image/jpeg' | 'image/gif'
  const base64 = m[2].replace(/\s+/g, '')
  if (!base64) return null
  return { mime, base64, normalizedUrl: `data:${mime};base64,${base64}` }
}

function decodeBase64Prefix(base64: string, maxBytes: number): Uint8Array | null {
  try {
    const clean = base64.replace(/\s+/g, '')
    const maxChars = Math.min(clean.length, Math.ceil(maxBytes / 3) * 4)
    const slice = clean.slice(0, maxChars - (maxChars % 4))
    if (!slice) return null
    if (typeof atob === 'function') {
      const bin = atob(slice)
      const bytes = new Uint8Array(bin.length)
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
      return bytes
    }
    return Uint8Array.from(Buffer.from(slice, 'base64'))
  } catch {
    return null
  }
}

/**
 * Synchronously read natural pixel dimensions from PNG, GIF, or JPEG header
 * bytes inside a base64 data URL so pasted images with omitted HTML width/height
 * never get dropped on save.
 */
export function decodeImageDimensionsFromDataUrl(
  dataUrl: string,
): { widthPx: number; heightPx: number } | null {
  const parsed = parsePersistableDataUrl(dataUrl)
  if (!parsed) return null
  if (parsed.mime === 'image/png') {
    const bytes = decodeBase64Prefix(parsed.base64, 32)
    if (
      !bytes ||
      bytes.length < 24 ||
      bytes[0] !== 0x89 ||
      bytes[1] !== 0x50 ||
      bytes[2] !== 0x4e ||
      bytes[3] !== 0x47
    )
      return null
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    const widthPx = view.getUint32(16, false)
    const heightPx = view.getUint32(20, false)
    return widthPx > 0 && heightPx > 0 ? { widthPx, heightPx } : null
  }
  if (parsed.mime === 'image/gif') {
    const bytes = decodeBase64Prefix(parsed.base64, 16)
    if (!bytes || bytes.length < 10 || bytes[0] !== 0x47 || bytes[1] !== 0x49 || bytes[2] !== 0x46)
      return null
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    const widthPx = view.getUint16(6, true)
    const heightPx = view.getUint16(8, true)
    return widthPx > 0 && heightPx > 0 ? { widthPx, heightPx } : null
  }
  // JPEG: scan SOF markers within first 64KB (EXIF/ICC chunks can precede SOF)
  const bytes = decodeBase64Prefix(parsed.base64, 65536)
  if (!bytes || bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) return null
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let off = 2
  while (off + 8 < bytes.length) {
    if (bytes[off] !== 0xff) {
      off++
      continue
    }
    while (off < bytes.length && bytes[off] === 0xff) off++
    if (off >= bytes.length) break
    const marker = bytes[off++]
    if (marker === 0xd9 || marker === 0xda) break
    if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue
    if (off + 2 > bytes.length) break
    const segLen = view.getUint16(off, false)
    if (segLen < 2 || off + segLen > bytes.length) break
    const isSof =
      (marker >= 0xc0 && marker <= 0xc3) ||
      (marker >= 0xc5 && marker <= 0xc7) ||
      (marker >= 0xc9 && marker <= 0xcb) ||
      (marker >= 0xcd && marker <= 0xcf)
    if (isSof && off + 7 <= bytes.length) {
      const heightPx = view.getUint16(off + 3, false)
      const widthPx = view.getUint16(off + 5, false)
      return widthPx > 0 && heightPx > 0 ? { widthPx, heightPx } : null
    }
    off += segLen
  }
  return null
}

/** Resolve missing width/height from image header bytes, preserving aspect ratio and capping unstyled inserts. */
export function resolveImageDimensions(
  src: string,
  widthPx: number | null,
  heightPx: number | null,
  maxWidthPx = DEFAULT_MAX_PASTE_IMAGE_WIDTH_PX,
): { widthPx: number | null; heightPx: number | null } {
  const hasW = typeof widthPx === 'number' && Number.isFinite(widthPx) && widthPx > 0
  const hasH = typeof heightPx === 'number' && Number.isFinite(heightPx) && heightPx > 0
  if (hasW && hasH) return { widthPx, heightPx }
  const natural = decodeImageDimensionsFromDataUrl(src)
  if (!natural) return { widthPx: hasW ? widthPx : null, heightPx: hasH ? heightPx : null }
  if (hasW && !hasH) {
    return {
      widthPx,
      heightPx: Math.max(1, Math.round((widthPx * natural.heightPx) / natural.widthPx)),
    }
  }
  if (!hasW && hasH) {
    return {
      widthPx: Math.max(1, Math.round((heightPx * natural.widthPx) / natural.heightPx)),
      heightPx,
    }
  }
  const scale = Math.min(1, maxWidthPx / natural.widthPx)
  return {
    widthPx: Math.max(1, Math.round(natural.widthPx * scale)),
    heightPx: Math.max(1, Math.round(natural.heightPx * scale)),
  }
}

function packAttrs(
  attrs: Record<string, unknown>,
  allowedKeys: ReadonlySet<string>,
  extra?: Record<string, unknown>,
): Record<string, unknown> {
  const out: Record<string, unknown> = {}
  for (const key of allowedKeys) {
    const val = attrs[key]
    if (val !== null && val !== undefined && val !== '') out[key] = val
  }
  if (extra) Object.assign(out, extra)
  return out
}

function withDomAttrs(spec: DOMOutputSpec, extra: Record<string, string>): DOMOutputSpec {
  if (!Array.isArray(spec) || typeof spec[0] !== 'string') return spec
  const [tag, second, ...rest] = spec
  const hasAttrs =
    second !== null &&
    second !== undefined &&
    typeof second === 'object' &&
    !Array.isArray(second) &&
    !(typeof Node !== 'undefined' && second instanceof Node)
  if (hasAttrs) {
    return [tag, { ...(second as Record<string, unknown>), ...extra }, ...rest] as DOMOutputSpec
  }
  return [tag, { ...extra }, ...(second === undefined ? [] : [second]), ...rest] as DOMOutputSpec
}

/**
 * Synchronously transcode a non-persistable raster/SVG image (or lazy media
 * URL) into a PNG data URL when an already-decoded <img> exists in the live DOM.
 */
function tryTranscodeImageFromDom(src: string, rootDom?: Element | null): string | null {
  if (!src || typeof document === 'undefined') return null
  const scope = rootDom ?? document
  const imgs = scope.querySelectorAll('img')
  for (const el of imgs) {
    const img = el as HTMLImageElement
    if (img.getAttribute('src') !== src) continue
    if (!img.complete || !img.naturalWidth || !img.naturalHeight) continue
    try {
      const canvas = document.createElement('canvas')
      canvas.width = img.naturalWidth
      canvas.height = img.naturalHeight
      const ctx = canvas.getContext('2d')
      if (!ctx) return null
      ctx.drawImage(img, 0, 0)
      return canvas.toDataURL('image/png')
    } catch {
      return null
    }
  }
  return null
}

function parseDataUrlParts(
  dataUrl: string,
): { mime: string; base64: string; normalizedUrl: string } | null {
  return parsePersistableDataUrl(dataUrl)
}

/** Restore full DocProtected attrs from a clipboard payload attribute, if present. */
export function parseProtectedPayload(
  el: HTMLElement,
  isLazyValid: (src: string) => boolean,
): Record<string, unknown> | null {
  const payload = parseJsonAttr(el, PROTECTED_PAYLOAD_ATTR)
  if (!payload || typeof payload.blockType !== 'string') return null
  const sameDoc = payload.__docSession === activeDocSessionId
  const out: Record<string, unknown> = {}
  for (const key of PROTECTED_RESTORE_KEYS) {
    if (!(key in payload)) continue
    if (key === 'docxIndex' && !sameDoc) continue
    out[key] = payload[key]
  }
  if (out.blockType === 'image') {
    let src = typeof out.imageDataUrl === 'string' ? out.imageDataUrl : ''
    const normalized = parsePersistableDataUrl(src)
    if (normalized) {
      src = normalized.normalizedUrl
      out.imageDataUrl = src
    } else if (src && !PERSISTABLE_IMAGE_URL.test(src) && !isLazyValid(src)) {
      const gen = out.genImage as { base64?: string; mime?: string } | null | undefined
      if (gen?.base64 && gen?.mime) {
        src = `data:${gen.mime};base64,${gen.base64}`
        out.imageDataUrl = src
      }
    }
    const img = el.querySelector?.('img.doc-protected-img') as HTMLImageElement | null
    const rawW = positiveImgPx(out.imageWidthPx, img, 'width')
    const rawH = positiveImgPx(out.imageHeightPx, img, 'height')
    const resolved = resolveImageDimensions(src, rawW, rawH)
    out.imageWidthPx = resolved.widthPx
    out.imageHeightPx = resolved.heightPx
    // Ensure a persistable image without an active docxIndex carries genImage so save never drops it.
    if (out.docxIndex == null && !out.genImage && typeof out.imageDataUrl === 'string') {
      const parts = parseDataUrlParts(out.imageDataUrl)
      if (parts && typeof out.imageWidthPx === 'number' && typeof out.imageHeightPx === 'number') {
        out.genImage = {
          base64: parts.base64,
          mime: parts.mime,
          widthPx: out.imageWidthPx,
          heightPx: out.imageHeightPx,
        }
      }
    }
  }
  return out
}

/** Restore DocInlineImage attrs from clipboard payload or fallback DOM attributes. */
export function parseInlineImageEl(el: HTMLElement): Record<string, unknown> | false {
  const img =
    el.tagName === 'IMG'
      ? (el as HTMLImageElement)
      : (el.querySelector?.('img[data-inline-image]') as HTMLImageElement | null)
  const payload =
    parseJsonAttr(el, INLINE_IMAGE_PAYLOAD_ATTR) ?? parseJsonAttr(img, INLINE_IMAGE_PAYLOAD_ATTR)
  if (payload) {
    const sameDoc = payload.__docSession === activeDocSessionId
    const out: Record<string, unknown> = {}
    for (const key of INLINE_IMAGE_RESTORE_KEYS) {
      if (!(key in payload)) continue
      // Cross-document paste cannot reuse source r:embed relationship IDs;
      // clearing xml lets convert.ts emit fresh <w:drawing> bytes via newPictureXml.
      if (key === 'xml' && !sameDoc && !payload.rule) {
        continue
      }
      out[key] = payload[key]
    }
    if (!out.dataUrl && img) {
      const src = img.getAttribute('src') ?? ''
      if (src) out.dataUrl = src
    }
    if (typeof out.dataUrl === 'string') {
      const norm = parsePersistableDataUrl(out.dataUrl)
      if (norm) out.dataUrl = norm.normalizedUrl
    }
    const rawW = positiveImgPx(out.widthPx, img, 'width')
    const rawH = positiveImgPx(out.heightPx, img, 'height')
    const resolved = resolveImageDimensions(String(out.dataUrl ?? ''), rawW, rawH)
    out.widthPx = resolved.widthPx
    out.heightPx = resolved.heightPx
    return out
  }
  if (!img) return false
  let src = img.getAttribute('src') ?? ''
  if (!src) return false
  const norm = parsePersistableDataUrl(src)
  if (norm) src = norm.normalizedUrl
  const resolved = resolveImageDimensions(
    src,
    positiveImgPx(null, img, 'width'),
    positiveImgPx(null, img, 'height'),
  )
  return {
    dataUrl: src,
    widthPx: resolved.widthPx,
    heightPx: resolved.heightPx,
    xml: '',
  }
}

/** Restore DocInlineMath attrs from clipboard payload or fallback DOM text. */
export function parseInlineMathEl(el: HTMLElement): Record<string, unknown> {
  const payload = parseJsonAttr(el, INLINE_MATH_PAYLOAD_ATTR)
  if (payload) {
    const out: Record<string, unknown> = {}
    for (const key of INLINE_MATH_RESTORE_KEYS) {
      if (key in payload) out[key] = payload[key]
    }
    return out
  }
  const text = (el.textContent ?? '').trim()
  const latex = el.getAttribute('data-latex') || null
  return { text, ...(latex ? { latex } : {}) }
}

/** Restore allowlisted node attrs from `data-dt-attrs`. */
export function parseNodeAttrsEl(
  el: HTMLElement,
  allowedKeys: ReadonlySet<string>,
): Record<string, unknown> | null {
  const payload = parseJsonAttr(el, NODE_ATTRS_PAYLOAD_ATTR)
  if (!payload) return null
  const out: Record<string, unknown> = {}
  for (const key of allowedKeys) {
    if (key in payload) out[key] = payload[key]
  }
  return out
}

/**
 * Create a ProseMirror DOMSerializer used exclusively for copy/cut clipboard
 * HTML generation. Keeps the live editor DOM untouched while embedding full
 * rich payloads for images, embeds, inline atoms, and table formatting.
 */
export function createClipboardSerializer(
  schema: Schema,
  getViewDom?: () => HTMLElement | null,
): DOMSerializer {
  const base = DOMSerializer.fromSchema(schema)
  const nodes: Record<string, (node: PmNode) => DOMOutputSpec> = { ...base.nodes }

  if (nodes.docProtected) {
    const orig = nodes.docProtected
    nodes.docProtected = (node) => {
      const packed = packAttrs(node.attrs, PROTECTED_RESTORE_KEYS, {
        __docSession: activeDocSessionId,
      })
      let spec = orig(node)
      if (
        packed.blockType === 'image' &&
        typeof packed.imageDataUrl === 'string' &&
        !PERSISTABLE_IMAGE_URL.test(packed.imageDataUrl)
      ) {
        const png = tryTranscodeImageFromDom(packed.imageDataUrl, getViewDom?.())
        if (png) {
          packed.imageDataUrl = png
          const parts = parseDataUrlParts(png)
          if (
            parts &&
            typeof packed.imageWidthPx === 'number' &&
            typeof packed.imageHeightPx === 'number'
          ) {
            packed.genImage = {
              base64: parts.base64,
              mime: parts.mime,
              widthPx: packed.imageWidthPx,
              heightPx: packed.imageHeightPx,
            }
          }
          // Replace the emitted spec with one carrying the transcoded PNG src so
          // external apps / fallback img rules also receive a valid bitmap.
          spec = orig(node.type.create({ ...node.attrs, imageDataUrl: png }))
        }
      }
      return withDomAttrs(spec, {
        [DT_CLIP_ATTR]: '1',
        [PROTECTED_PAYLOAD_ATTR]: JSON.stringify(packed),
      })
    }
  }

  if (nodes.docInlineImage) {
    const orig = nodes.docInlineImage
    nodes.docInlineImage = (node) => {
      const packed = packAttrs(node.attrs, INLINE_IMAGE_RESTORE_KEYS, {
        __docSession: activeDocSessionId,
      })
      let spec = orig(node)
      if (
        !packed.rule &&
        typeof packed.dataUrl === 'string' &&
        !PERSISTABLE_IMAGE_URL.test(packed.dataUrl)
      ) {
        const png = tryTranscodeImageFromDom(packed.dataUrl, getViewDom?.())
        if (png) {
          packed.dataUrl = png
          spec = orig(node.type.create({ ...node.attrs, dataUrl: png }))
        }
      }
      return withDomAttrs(spec, {
        [DT_CLIP_ATTR]: '1',
        [INLINE_IMAGE_PAYLOAD_ATTR]: JSON.stringify(packed),
      })
    }
  }

  if (nodes.docInlineMath) {
    const orig = nodes.docInlineMath
    nodes.docInlineMath = (node) =>
      withDomAttrs(orig(node), {
        [DT_CLIP_ATTR]: '1',
        [INLINE_MATH_PAYLOAD_ATTR]: JSON.stringify(packAttrs(node.attrs, INLINE_MATH_RESTORE_KEYS)),
      })
  }

  const wrapSimple = (name: string, keys: ReadonlySet<string>, markClip = false) => {
    const orig = nodes[name]
    if (!orig) return
    nodes[name] = (node) => {
      const packed = packAttrs(node.attrs, keys)
      const extra: Record<string, string> = {}
      if (markClip) extra[DT_CLIP_ATTR] = '1'
      if (Object.keys(packed).length > 0) extra[NODE_ATTRS_PAYLOAD_ATTR] = JSON.stringify(packed)
      return Object.keys(extra).length > 0 ? withDomAttrs(orig(node), extra) : orig(node)
    }
  }

  wrapSimple('docRuby', DOC_RUBY_RESTORE_KEYS, true)
  wrapSimple('docNoteRef', DOC_NOTE_REF_RESTORE_KEYS, true)
  wrapSimple('docXeMark', DOC_XE_MARK_RESTORE_KEYS, true)
  wrapSimple('docTable', DOC_TABLE_RESTORE_KEYS, true)
  wrapSimple('docTableRow', DOC_TABLE_ROW_RESTORE_KEYS)
  wrapSimple('docTableCell', DOC_TABLE_CELL_RESTORE_KEYS)
  wrapSimple('docTableHeader', DOC_TABLE_CELL_RESTORE_KEYS)
  wrapSimple('docCellBoxes', DOC_CELL_BOXES_RESTORE_KEYS, true)
  wrapSimple('docNestedTable', DOC_NESTED_TABLE_RESTORE_KEYS, true)

  const serializer = new DOMSerializer(nodes, base.marks)
  const serialize = serializer.serializeFragment.bind(serializer)
  serializer.serializeFragment = (fragment, options, target) => {
    const dom = serialize(fragment, options, target)
    writePageLayout(fragment, dom)
    return dom
  }
  return serializer
}

/**
 * Pull a selection the browser already shows, but ProseMirror has not read
 * yet, into the editor state. `selectionchange` arrives asynchronously, so a
 * copy or cut pressed right after a keyboard selection still saw an empty
 * state selection; ProseMirror then left the event to the browser, whose HTML
 * carries no picture payload, and the pasted picture was lost on save.
 */
export function syncPendingDomSelection(view: EditorView): void {
  const observer = (
    view as unknown as { domObserver?: { forceFlush(): void; flush(): void } } | undefined
  )?.domObserver
  // forceFlush runs a delayed flush, which would otherwise make flush() a no-op
  observer?.forceFlush()
  observer?.flush()
}

function isSelectionInsideTableCell(state: EditorState): boolean {
  const { $from } = state.selection
  for (let d = $from.depth; d > 0; d--) {
    const name = $from.node(d).type.name
    if (name === 'docTableCell' || name === 'docTableHeader') return true
  }
  return false
}

function convertProtectedImagesToInline(fragment: Fragment, schema: Schema): Fragment | null {
  const inlineImgType = schema.nodes.docInlineImage
  const paraType = schema.nodes.docParagraph
  if (!inlineImgType || !paraType) return null
  let changed = false
  const mapped: PmNode[] = []
  fragment.forEach((node) => {
    if (
      node.type.name === 'docProtected' &&
      node.attrs.blockType === 'image' &&
      typeof node.attrs.imageDataUrl === 'string' &&
      node.attrs.imageDataUrl
    ) {
      changed = true
      const imgNode = inlineImgType.create({
        dataUrl: node.attrs.imageDataUrl,
        widthPx: node.attrs.imageWidthPx ?? null,
        heightPx: node.attrs.imageHeightPx ?? null,
        rotDeg: node.attrs.imageRotDeg ?? null,
        flipH: !!node.attrs.imageFlipH,
        flipV: !!node.attrs.imageFlipV,
        border: node.attrs.imageBorder ?? null,
      })
      const align =
        node.attrs.imageAlign === 'center' || node.attrs.imageAlign === 'right'
          ? node.attrs.imageAlign
          : null
      mapped.push(paraType.create(align ? { align } : null, imgNode))
      return
    }
    if (node.content.size > 0) {
      const sub = convertProtectedImagesToInline(node.content, schema)
      if (sub) {
        changed = true
        mapped.push(node.copy(sub))
        return
      }
    }
    mapped.push(node)
  })
  return changed ? Fragment.from(mapped) : null
}

/**
 * When pasting into an isolating table cell (which forbids block `docProtected`
 * nodes), convert pasted `docProtected` images into `docInlineImage` paragraphs
 * so images survive pasting into tables instead of being dropped.
 */
export function adaptPastedSliceForTarget(slice: Slice, state: EditorState): Slice {
  if (!isSelectionInsideTableCell(state)) return slice
  const converted = convertProtectedImagesToInline(slice.content, state.schema)
  if (!converted) return slice
  return new Slice(converted, slice.openStart, slice.openEnd)
}

async function fetchImageAsPersistableDataUrl(src: string): Promise<{
  dataUrl: string
  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
} | null> {
  try {
    const res = await fetch(src)
    if (!res.ok) return null
    const blob = await res.blob()
    const rawDataUrl = await new Promise<string | null>((resolve) => {
      const reader = new FileReader()
      reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : null)
      reader.onerror = () => resolve(null)
      reader.readAsDataURL(blob)
    })
    if (!rawDataUrl) return null
    const parsed = parsePersistableDataUrl(rawDataUrl)
    if (parsed) {
      return { dataUrl: parsed.normalizedUrl, base64: parsed.base64, mime: parsed.mime }
    }
    // Transcode webp/bmp/svg to PNG via offscreen canvas
    const pngUrl = await new Promise<string | null>((resolve) => {
      const img = new Image()
      img.crossOrigin = 'anonymous'
      img.onload = () => {
        if (!img.naturalWidth || !img.naturalHeight) return resolve(null)
        try {
          const canvas = document.createElement('canvas')
          canvas.width = img.naturalWidth
          canvas.height = img.naturalHeight
          const ctx = canvas.getContext('2d')
          if (!ctx) return resolve(null)
          ctx.drawImage(img, 0, 0)
          resolve(canvas.toDataURL('image/png'))
        } catch {
          resolve(null)
        }
      }
      img.onerror = () => resolve(null)
      img.src = rawDataUrl
    })
    if (!pngUrl) return null
    const pngParsed = parsePersistableDataUrl(pngUrl)
    return pngParsed
      ? { dataUrl: pngParsed.normalizedUrl, base64: pngParsed.base64, mime: pngParsed.mime }
      : null
  } catch {
    return null
  }
}

/**
 * Materialize any pasted image nodes that still hold a `genoffice-docx-media://`
 * lazy URL without a local anchor (e.g. pasted into a table cell as `docInlineImage`
 * with empty `xml`, or pasted cross-document as `docProtected` without `docxIndex`)
 * into self-contained base64 data URLs before autosave/save runs.
 */
export async function materializeLazyPastedImages(editor: Editor): Promise<boolean> {
  if (editor.isDestroyed) return false
  const targets: Array<{
    pos: number
    kind: 'docProtected' | 'docInlineImage'
    src: string
  }> = []
  editor.state.doc.descendants((node, pos) => {
    if (
      node.type.name === 'docProtected' &&
      node.attrs.blockType === 'image' &&
      node.attrs.docxIndex == null &&
      !node.attrs.genImage &&
      typeof node.attrs.imageDataUrl === 'string' &&
      parseLazyMediaUrl(node.attrs.imageDataUrl)
    ) {
      targets.push({ pos, kind: 'docProtected', src: node.attrs.imageDataUrl })
      return false
    }
    if (
      node.type.name === 'docInlineImage' &&
      !node.attrs.rule &&
      !node.attrs.xml &&
      typeof node.attrs.dataUrl === 'string' &&
      parseLazyMediaUrl(node.attrs.dataUrl)
    ) {
      targets.push({ pos, kind: 'docInlineImage', src: node.attrs.dataUrl })
      return false
    }
    return true
  })
  if (targets.length === 0) return false

  const resolvedMap = new Map<
    string,
    { dataUrl: string; base64: string; mime: 'image/png' | 'image/jpeg' | 'image/gif' }
  >()
  for (const t of targets) {
    if (resolvedMap.has(t.src)) continue
    const fetched = await fetchImageAsPersistableDataUrl(t.src)
    if (fetched) resolvedMap.set(t.src, fetched)
  }
  if (resolvedMap.size === 0 || editor.isDestroyed) return false

  const { state } = editor
  let tr = state.tr
  let changed = false
  state.doc.descendants((node, pos) => {
    if (
      node.type.name === 'docProtected' &&
      node.attrs.blockType === 'image' &&
      node.attrs.docxIndex == null &&
      !node.attrs.genImage &&
      typeof node.attrs.imageDataUrl === 'string'
    ) {
      const hit = resolvedMap.get(node.attrs.imageDataUrl)
      if (!hit) return false
      const dims = resolveImageDimensions(
        hit.dataUrl,
        typeof node.attrs.imageWidthPx === 'number' ? node.attrs.imageWidthPx : null,
        typeof node.attrs.imageHeightPx === 'number' ? node.attrs.imageHeightPx : null,
      )
      tr = tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        imageDataUrl: hit.dataUrl,
        imageWidthPx: dims.widthPx,
        imageHeightPx: dims.heightPx,
        ...(dims.widthPx && dims.heightPx
          ? {
              genImage: {
                base64: hit.base64,
                mime: hit.mime,
                widthPx: dims.widthPx,
                heightPx: dims.heightPx,
              },
            }
          : {}),
      })
      changed = true
      return false
    }
    if (
      node.type.name === 'docInlineImage' &&
      !node.attrs.rule &&
      !node.attrs.xml &&
      typeof node.attrs.dataUrl === 'string'
    ) {
      const hit = resolvedMap.get(node.attrs.dataUrl)
      if (!hit) return false
      const dims = resolveImageDimensions(
        hit.dataUrl,
        typeof node.attrs.widthPx === 'number' ? node.attrs.widthPx : null,
        typeof node.attrs.heightPx === 'number' ? node.attrs.heightPx : null,
      )
      tr = tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        dataUrl: hit.dataUrl,
        widthPx: dims.widthPx,
        heightPx: dims.heightPx,
      })
      changed = true
      return false
    }
    return true
  })
  if (changed) {
    tr.setMeta('addToHistory', false)
    editor.view.dispatch(tr)
  }
  return changed
}
