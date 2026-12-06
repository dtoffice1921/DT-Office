/**
 * Fetches a workbook image as a data URL. Lives apart from the visual layer
 * so a picture inside a note can be shown the same way an in-cell picture is,
 * by id, without either place owning the other's component.
 */
import { useEffect, useState } from 'react'

import { isMetafileMime, metafileToDataUrl } from '@dtoffice/docx-engine/metafile'

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i)
  return bytes
}

/// A workbook media part as a data URL; metafiles rasterize to PNG first.
/// Null when the bytes cannot be rendered.
export async function workbookMediaDataUrl(media: {
  readonly mediaType: string
  readonly base64: string
}): Promise<string | null> {
  if (isMetafileMime(media.mediaType)) {
    return metafileToDataUrl(base64ToBytes(media.base64), media.mediaType)
  }
  return `data:${media.mediaType};base64,${media.base64}`
}

const NATIVE_EXCEL_IMAGE_TYPES = new Set(['image/png', 'image/jpeg', 'image/gif'])

/** Convert WebP/BMP/SVG data URLs to PNG via offscreen canvas so xlsx save never drops them. */
export function rasterizeDataUrlToPng(dataUrl: string): Promise<string | null> {
  const mime = /^data:([^;,]+)[;,]/i.exec(dataUrl)?.[1]?.toLowerCase() ?? ''
  if (NATIVE_EXCEL_IMAGE_TYPES.has(mime)) return Promise.resolve(dataUrl)
  if (typeof document === 'undefined' || typeof Image === 'undefined') return Promise.resolve(null)
  return new Promise((resolve) => {
    const img = new Image()
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas')
        canvas.width = Math.max(1, img.naturalWidth || 1)
        canvas.height = Math.max(1, img.naturalHeight || 1)
        const ctx = canvas.getContext('2d')
        if (!ctx) {
          resolve(null)
          return
        }
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height)
        resolve(canvas.toDataURL('image/png'))
      } catch {
        resolve(null)
      }
    }
    img.onerror = () => resolve(null)
    img.src = dataUrl
  })
}

const MAX_MEDIA_CACHE_ENTRIES = 256
const mediaUrlCache = new Map<string, Promise<string | null>>()

export function clearWorkbookMediaCache(sessionId?: string): void {
  if (sessionId === undefined) {
    mediaUrlCache.clear()
    return
  }
  const prefix = `${sessionId}:`
  for (const key of mediaUrlCache.keys()) {
    if (key.startsWith(prefix)) mediaUrlCache.delete(key)
  }
}

export function loadWorkbookMediaCached(
  sessionId: string,
  visualId: string,
): Promise<string | null> {
  const key = `${sessionId}:${visualId}`
  const existing = mediaUrlCache.get(key)
  if (existing) {
    // Refresh LRU order
    mediaUrlCache.delete(key)
    mediaUrlCache.set(key, existing)
    return existing
  }
  const promise = window.desktopApi
    .readWorkbookMedia({ sessionId, visualId })
    .then((media) => workbookMediaDataUrl(media))
    .catch((reason: unknown) => {
      // Unsupported or unreadable media degrades to an empty frame; the
      // grid must never show the failure text.
      console.warn(`workbook media unavailable (${visualId})`, reason)
      mediaUrlCache.delete(key)
      return null
    })
  mediaUrlCache.set(key, promise)
  if (mediaUrlCache.size > MAX_MEDIA_CACHE_ENTRIES) {
    const oldest = mediaUrlCache.keys().next().value
    if (oldest !== undefined) mediaUrlCache.delete(oldest)
  }
  return promise
}

/// Lazily fetches a workbook image as a data URL (metafiles rasterize to PNG
/// first). Pass an undefined sessionId to skip fetching.
export function useWorkbookMediaUrl(
  sessionId: string | undefined,
  visualId: string,
): { url: string | null; unavailable: boolean } {
  const [url, setUrl] = useState<string | null>(null)
  const [unavailable, setUnavailable] = useState(false)

  useEffect(() => {
    if (sessionId === undefined) {
      setUrl(null)
      setUnavailable(false)
      return
    }
    let isCurrent = true
    setUnavailable(false)
    void loadWorkbookMediaCached(sessionId, visualId).then((next) => {
      if (!isCurrent) return
      if (next) setUrl(next)
      else setUnavailable(true)
    })
    return () => {
      isCurrent = false
    }
  }, [sessionId, visualId])

  return { url, unavailable }
}
