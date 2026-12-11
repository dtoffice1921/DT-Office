/**
 * The Word editor's picture menu (Save Image As, Copy Image), answered in the
 * page. Electron reads the picture in its main process; here the web view
 * already holds it (a data URL or an app asset URL), so the bytes are read
 * where they are and Rust only asks where to write them.
 */
import {
  copyImageDisplaySize,
  validCopyImageDataUrl,
} from '../../../docs/src/main/copy-image-guard'
import type { HandlerContext, JsHandler } from './ipc-renderer'

/** Same budget as Electron's remote image downloads. */
export const MAX_IMAGE_BYTES = 50 * 1024 * 1024

const EXT_BY_MIME: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
  'image/bmp': 'bmp',
  'image/svg+xml': 'svg',
  'image/avif': 'avif',
  'image/tiff': 'tif',
}
const IMAGE_FILE = /\.(png|jpe?g|gif|webp|bmp|svg|avif|tiff?)$/i

/** file: would read local files; blob: and javascript: never name a saved picture. */
export function isSavableImageUrl(url: string): boolean {
  return /^[a-z][a-z0-9+.-]*:/i.test(url) && !/^(file|blob|javascript|about):/i.test(url)
}

/** The URL's own image file name, else image.<extension of the MIME type>. */
export function suggestImageFileName(url: string, mime: string | null | undefined): string {
  let name = ''
  if (!/^data:/i.test(url)) {
    try {
      name = decodeURIComponent(new URL(url).pathname).split('/').pop() ?? ''
    } catch {
      name = ''
    }
  }
  if (name && IMAGE_FILE.test(name)) return name
  const key = (mime ?? '').split(';')[0]!.trim().toLowerCase()
  return `image.${EXT_BY_MIME[key] ?? 'png'}`
}

/** Decode a data URL, or null when malformed or over the budget. */
export function decodeDataUrl(url: string): { bytes: Uint8Array; mime: string | null } | null {
  // one parameter per `;` run: no backtracking blow-up on a URL without a comma
  const m = /^data:([^;,]*)((?:;[^;,]*)*),([\s\S]*)$/i.exec(url)
  if (!m) return null
  const payload = m[3] ?? ''
  if (payload.length > Math.ceil((MAX_IMAGE_BYTES * 4) / 3)) return null
  const isBase64 = (m[2] ?? '').split(';').some((p) => p.toLowerCase() === 'base64')
  let bytes: Uint8Array
  try {
    if (isBase64) {
      const binary = atob(payload)
      bytes = new Uint8Array(binary.length)
      for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i)
    } else {
      bytes = new TextEncoder().encode(decodeURIComponent(payload))
    }
  } catch {
    return null
  }
  if (bytes.length > MAX_IMAGE_BYTES) return null
  return { bytes, mime: m[1] || null }
}

async function readImage(url: string): Promise<{ bytes: Uint8Array; mime: string | null }> {
  if (/^data:/i.test(url)) {
    const decoded = decodeDataUrl(url)
    if (!decoded) throw new Error('malformed or oversized data URL')
    return decoded
  }
  const res = await fetch(url)
  if (!res.ok) throw new Error(`fetch failed: HTTP ${res.status}`)
  const body = new Uint8Array(await res.arrayBuffer())
  if (body.length > MAX_IMAGE_BYTES) throw new Error('image too large')
  return { bytes: body, mime: res.headers.get('content-type') }
}

/** A picture as PNG for other apps: decoded by the web view, drawn on a canvas. */
function pngOf(doc: Document, url: string): Promise<{ blob: Blob; width: number; height: number }> {
  return new Promise((resolve, reject) => {
    const img = doc.createElement('img')
    img.onload = () => {
      const canvas = doc.createElement('canvas')
      canvas.width = img.naturalWidth
      canvas.height = img.naturalHeight
      const ctx = canvas.getContext('2d')
      if (!ctx || canvas.width === 0 || canvas.height === 0) {
        reject(new Error('image has no pixels'))
        return
      }
      ctx.drawImage(img, 0, 0)
      canvas.toBlob((blob) => {
        if (blob) resolve({ blob, width: canvas.width, height: canvas.height })
        else reject(new Error('png encode failed'))
      }, 'image/png')
    }
    img.onerror = () => reject(new Error('image did not decode'))
    img.src = url
  })
}

function escapeAttr(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
}

/**
 * Copy Image: a PNG bitmap for other apps plus `<img>` html (display size and
 * layout meta) for a paste back into a document, as Electron writes them.
 * The clipboard item is created at once, inside the menu click, with promised
 * contents: WebKit only lets a page write the clipboard during a user gesture.
 */
export async function copyImage(
  doc: Document | undefined,
  dataUrl: unknown,
  meta: unknown,
): Promise<boolean> {
  if (!doc || !validCopyImageDataUrl(dataUrl) || !dataUrl.startsWith('data:')) return false
  const clipboard = doc.defaultView?.navigator.clipboard
  const Item = (doc.defaultView as (Window & { ClipboardItem?: typeof ClipboardItem }) | null)
    ?.ClipboardItem
  if (!clipboard || !Item) return false
  const png = pngOf(doc, dataUrl)
  const html = png.then(({ width, height }) => {
    const size = copyImageDisplaySize(meta)
    const w = size.width ?? width
    const h = size.height ?? height
    const metaAttr =
      typeof meta === 'string' && meta.length <= 2048
        ? ` data-image-meta="${escapeAttr(meta)}"`
        : ''
    return new Blob([`<img src="${dataUrl}" width="${w}" height="${h}"${metaAttr}>`], {
      type: 'text/html',
    })
  })
  try {
    await clipboard.write([new Item({ 'image/png': png.then((p) => p.blob), 'text/html': html })])
    return true
  } catch (error) {
    console.warn('[tauri-compat] copy image:', error)
    return false
  }
}

export function createImageHandlers(
  doc: Document | undefined = globalThis.document,
): Record<string, JsHandler> {
  return {
    // (src): Save Image As
    'docs:save-image-as': async (context: HandlerContext, args) => {
      const src = args[0]
      if (typeof src !== 'string' || !isSavableImageUrl(src)) return { ok: false }
      let image: { bytes: Uint8Array; mime: string | null }
      try {
        image = await readImage(src)
      } catch (error) {
        return { ok: false, error: String(error) }
      }
      return context.forwardInvoke('docs:save-image-bytes', [
        suggestImageFileName(src, image.mime),
        image.bytes,
      ])
    },
    // (dataUrl, metaJson?): Copy Image
    'docs:copy-image-to-clipboard': (_context, args) => copyImage(doc, args[0], args[1]),
  }
}
