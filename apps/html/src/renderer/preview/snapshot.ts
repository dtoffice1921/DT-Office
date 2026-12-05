import { stripCssImports, stripUnsafeSnapshotMarkup } from '../../shared/snapshot-sanitize'

export interface CapturedSnapshot {
  html: string
  taintedCanvasCount: number
}

const URL_ATTRS = ['href', 'xlink:href', 'src', 'action', 'formaction', 'poster', 'data', 'background']

function isUnsafeUrl(raw: string): boolean {
  const normalized = raw
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0020]+/g, '')
    .toLowerCase()
  return (
    normalized.startsWith('javascript:') ||
    normalized.startsWith('vbscript:') ||
    normalized.startsWith('data:text/html')
  )
}

function copyCanvasLayoutAttributes(src: HTMLCanvasElement, dst: HTMLElement): void {
  const id = src.getAttribute('id')
  const cls = src.getAttribute('class')
  const style = src.getAttribute('style')
  if (id) dst.setAttribute('id', id)
  if (cls) dst.setAttribute('class', cls)
  if (style) dst.setAttribute('style', style)
  const wAttr = src.getAttribute('width')
  const hAttr = src.getAttribute('height')
  if (wAttr && !dst.style.width) dst.style.width = /^\d+$/.test(wAttr) ? `${wAttr}px` : wAttr
  if (hAttr && !dst.style.height) dst.style.height = /^\d+$/.test(hAttr) ? `${hAttr}px` : hAttr
}

/**
 * Strip inspector chrome, active/embedded elements (`script`, `iframe`, `object`,
 * `embed`, `foreignObject`), untrusted `<base>`, CSS `@import`, `on*` handlers,
 * form actions, external `<use>`, and unsafe URLs from a cloned Document subtree.
 */
export function sanitizeSnapshotRoot(root: Element): void {
  for (const node of root.querySelectorAll(
    '[data-gx-inspector], #__gx_inspector_style__, script, iframe, object, embed, foreignObject, foreignobject, meta[http-equiv="refresh" i]',
  )) {
    node.remove()
  }

  for (const base of root.querySelectorAll('base')) {
    const normalizedHref = (base.getAttribute('href') ?? '')
      // eslint-disable-next-line no-control-regex
      .replace(/[\u0000-\u0020]+/g, '')
      .toLowerCase()
    if (!normalizedHref.startsWith('html-asset://')) {
      base.remove()
    }
  }

  for (const styleEl of root.querySelectorAll('style')) {
    if (styleEl.textContent) {
      styleEl.textContent = stripCssImports(styleEl.textContent)
    }
  }

  const all = [root, ...root.querySelectorAll('*')]
  for (const el of all) {
    const tag = el.localName.toLowerCase()
    el.removeAttribute('data-gx-sid')
    el.removeAttribute('data-gx-hovered')
    el.removeAttribute('data-gx-selected')
    if (el.getAttribute('data-gx-editing') !== null) {
      el.removeAttribute('contenteditable')
      el.removeAttribute('data-gx-editing')
    }
    for (const attr of [...el.attributes]) {
      const lower = attr.name.toLowerCase()
      if (lower.startsWith('on')) {
        el.removeAttribute(attr.name)
        continue
      }
      if (lower === 'action' || lower === 'formaction') {
        el.removeAttribute(attr.name)
        continue
      }
      if (tag === 'use' && (lower === 'href' || lower === 'xlink:href')) {
        if (!attr.value.trim().startsWith('#')) {
          el.removeAttribute(attr.name)
        }
        continue
      }
      if (URL_ATTRS.includes(lower) && isUnsafeUrl(attr.value)) {
        if (lower === 'href') el.setAttribute(attr.name, '#')
        else el.removeAttribute(attr.name)
      }
    }
  }
}

/**
 * Freeze a live rendered `Document` into static, script-free HTML suitable for
 * hidden `printToPDF` / printing under `script-src 'none'`.
 *
 * Converts `<canvas>` elements via `toDataURL('image/png')`; tainted canvases
 * that throw `SecurityError` are replaced smoothly with a placeholder box so
 * the rest of the page still exports.
 */
export function captureDocumentSnapshot(doc: Document): CapturedSnapshot {
  const liveCanvases = [...doc.querySelectorAll('canvas')]
  let taintedCanvasCount = 0
  const canvasCaptures = liveCanvases.map((canvas) => {
    try {
      const dataUrl = canvas.toDataURL('image/png')
      return { ok: true as const, dataUrl, live: canvas }
    } catch {
      taintedCanvasCount += 1
      return { ok: false as const, dataUrl: '', live: canvas }
    }
  })

  const clone = doc.documentElement.cloneNode(true) as HTMLElement
  const clonedCanvases = [...clone.querySelectorAll('canvas')]
  for (let i = 0; i < clonedCanvases.length; i += 1) {
    const clonedCanvas = clonedCanvases[i]!
    const captured = canvasCaptures[i]
    if (captured?.ok && captured.dataUrl) {
      const img = doc.createElement('img')
      img.setAttribute('src', captured.dataUrl)
      img.setAttribute('alt', clonedCanvas.getAttribute('aria-label') || '')
      copyCanvasLayoutAttributes(captured.live, img)
      const wAttr = clonedCanvas.getAttribute('width')
      const hAttr = clonedCanvas.getAttribute('height')
      if (wAttr) img.setAttribute('width', wAttr)
      if (hAttr) img.setAttribute('height', hAttr)
      clonedCanvas.replaceWith(img)
    } else {
      const placeholder = doc.createElement('div')
      placeholder.setAttribute('data-gx-tainted-canvas', '1')
      if (captured?.live) copyCanvasLayoutAttributes(captured.live, placeholder)
      clonedCanvas.replaceWith(placeholder)
    }
  }

  sanitizeSnapshotRoot(clone)
  return {
    html: `<!doctype html>\n${stripUnsafeSnapshotMarkup(clone.outerHTML)}`,
    taintedCanvasCount,
  }
}

/**
 * Host-side defense-in-depth sanitization of a snapshot HTML string returned
 * over the isolated inspector channel.
 */
export function sanitizeSnapshotHtml(rawHtml: string): string {
  if (typeof DOMParser === 'function') {
    try {
      const parsed = new DOMParser().parseFromString(rawHtml, 'text/html')
      sanitizeSnapshotRoot(parsed.documentElement)
      return `<!doctype html>\n${stripUnsafeSnapshotMarkup(parsed.documentElement.outerHTML)}`
    } catch {
      // fall through to regex/tag sanitizer
    }
  }
  return stripUnsafeSnapshotMarkup(rawHtml)
}
