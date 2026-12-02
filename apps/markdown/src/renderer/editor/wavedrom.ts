import type { DiagramResult } from './diagrams'

export const WAVEDROM_LANGUAGE = 'wavedrom'

export const WAVEDROM_TEMPLATE = [
  '```wavedrom',
  '{ signal: [',
  "  { name: 'clk',  wave: 'p.....' },",
  "  { name: 'data', wave: 'x.345x', data: ['head', 'body', 'tail'] },",
  "  { name: 'req',  wave: '0.1..0' },",
  ']}',
  '```',
].join('\n')

type WaveDromModule = typeof import('wavedrom')
type Json5Module = typeof import('json5')

let loading: Promise<[WaveDromModule, Json5Module]> | null = null

/** Loaded on first use so documents without timing diagrams never pay for the bundle */
function loadWavedrom() {
  loading ??= Promise.all([import('wavedrom'), import('json5')]).then(([wd, json5]) => [
    wd,
    json5.default ?? json5,
  ])
  return loading
}

let renderSeq = 0

export async function renderWavedrom(
  source: string,
  deps?: { load?: () => Promise<[WaveDromModule, Json5Module]> },
): Promise<DiagramResult> {
  const preError = prevalidateWaveSource(source)
  if (preError) return { ok: false, error: preError }
  let wavedrom: WaveDromModule
  let json5: Json5Module
  try {
    ;[wavedrom, json5] = await (deps?.load ?? loadWavedrom)()
  } catch (err) {
    return {
      ok: false,
      error: `failed to load the wavedrom renderer: ${err instanceof Error ? err.message : String(err)}`,
    }
  }
  let parsed: unknown
  try {
    // WaveJSON is JS-object-literal flavoured (unquoted keys, single quotes, comments)
    parsed = json5.parse(source)
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  }
  if (!isWaveJson(parsed)) {
    return { ok: false, error: 'expected an object with a "signal", "assign" or "reg" array' }
  }
  try {
    const tree = wavedrom.renderAny(++renderSeq, parsed, wavedrom.waveSkin)
    if (tree[0] !== 'svg') return { ok: false, error: 'nothing to draw' }
    const scoped = scopeSkinStyles(wavedrom.onml.stringify(tree))
    const sanitized = sanitizeWavedromSvg(scoped)
    if (!sanitized) return { ok: false, error: 'invalid svg output' }
    return { ok: true, svg: sanitized }
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  }
}

const ALLOWED_SVG_TAGS = new Set([
  'svg',
  'g',
  'defs',
  'style',
  'title',
  'desc',
  'path',
  'rect',
  'circle',
  'ellipse',
  'line',
  'polyline',
  'polygon',
  'text',
  'tspan',
  'use',
  'symbol',
  'marker',
  'clippath',
  'lineargradient',
  'radialgradient',
  'stop',
  'mask',
  'pattern',
])

const UNSAFE_CSS_RE = /@import|expression\s*\(|javascript:|behavior\s*:|-moz-binding|url\s*\(\s*(?!['"]?#)/i
const UNSAFE_STYLE_RE = /expression\s*\(|javascript:|behavior\s*:|url\s*\(\s*(?!['"]?#)/i

/** Strip non-SVG elements, event handlers, external hrefs, and unsafe CSS from WaveDrom output. */
export function sanitizeWavedromSvg(svg: string): string | null {
  if (typeof DOMParser === 'undefined' || typeof XMLSerializer === 'undefined') {
    return null
  }
  const doc = new DOMParser().parseFromString(svg, 'image/svg+xml')
  const root = doc.documentElement
  if (!root || root.localName.toLowerCase() !== 'svg' || doc.querySelector('parsererror')) {
    return null
  }
  const cleanElement = (el: Element): void => {
    const children = Array.from(el.children)
    for (const child of children) {
      const tag = child.localName.toLowerCase()
      if (!ALLOWED_SVG_TAGS.has(tag)) {
        child.remove()
        continue
      }
      for (const attr of Array.from(child.attributes)) {
        const name = attr.name.toLowerCase()
        if (name.startsWith('on') || name === 'srcdoc' || name === 'formaction') {
          child.removeAttribute(attr.name)
          continue
        }
        if ((name === 'href' || name === 'xlink:href') && !attr.value.trim().startsWith('#')) {
          child.removeAttribute(attr.name)
          continue
        }
        if (name === 'style' && UNSAFE_STYLE_RE.test(attr.value)) {
          child.removeAttribute(attr.name)
        }
      }
      if (tag === 'style' && UNSAFE_CSS_RE.test(child.textContent ?? '')) {
        child.remove()
        continue
      }
      cleanElement(child)
    }
  }
  for (const attr of Array.from(root.attributes)) {
    const name = attr.name.toLowerCase()
    if (name.startsWith('on') || (name === 'style' && UNSAFE_STYLE_RE.test(attr.value))) {
      root.removeAttribute(attr.name)
    }
  }
  cleanElement(root)
  return new XMLSerializer().serializeToString(root)
}

/** Actionable pre-check before paying for the bundle; returns an error message or null */
export function prevalidateWaveSource(source: unknown): string | null {
  if (typeof source !== 'string') {
    return `expected WaveJSON text, got ${typeof source}: provide an object like { signal: [...] }`
  }
  if (!source.trim()) {
    return 'wavedrom source is empty: expected WaveJSON like { signal: [...] }'
  }
  // json5 allows leading comments; look past them for the object start
  const trimmed = source.replace(/^(?:\s+|\/\/[^\n]*|\/\*[\s\S]*?\*\/)+/, '')
  if (!trimmed.startsWith('{')) {
    const preview = trimmed.slice(0, 24)
    return `expected a WaveJSON object starting with "{", got "${preview}": provide an object like { signal: [...] }`
  }
  return null
}

export function isWaveJson(value: unknown): value is Record<string, unknown> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false
  const v = value as Record<string, unknown>
  let found = false
  for (const key of ['signal', 'assign', 'reg'] as const) {
    const arr = v[key]
    if (arr === undefined) continue
    if (!Array.isArray(arr)) return false
    if (arr.length === 0) continue
    // groups are nested arrays: ['name', { ... }, ...]
    if (!arr.every((entry) => typeof entry === 'object' && entry !== null)) return false
    found = true
  }
  return found
}

/**
 * The skin's inline stylesheet uses bare selectors (`text`, `.h1`, `.error`)
 * that an inline <svg> would apply to the whole page. Shapes are drawn via
 * <use>, whose shadow tree cannot see outer ancestors, so an ancestor prefix
 * would not reach them: namespace the class names instead.
 */
export function scopeSkinStyles(svg: string): string {
  return svg
    .replace(/<style([^>]*)>([\s\S]*?)<\/style>/g, (_m, attrs: string, css: string) => {
      const scoped = css.replace(/(^|\})\s*([^{}]+)\{/g, (_r, sep: string, selectors: string) => {
        const list = selectors
          .split(',')
          .map((s) => s.trim())
          .map((s) =>
            s.startsWith('.')
              ? s.replace(/\.([\w-]+)/g, (m, name: string) =>
                  name.startsWith('wd-') ? m : `.wd-${name}`,
                )
              : `svg.WaveDrom ${s}`,
          )
          .join(',')
        return `${sep}${list}{`
      })
      return `<style${attrs}>${scoped}</style>`
    })
    .replace(/\bclass="([^"]*)"/g, (m, names: string) =>
      names === 'WaveDrom'
        ? m
        : `class="${names
            .split(/\s+/)
            .filter(Boolean)
            .map((n) => (n.startsWith('wd-') ? n : `wd-${n}`))
            .join(' ')}"`,
    )
}
