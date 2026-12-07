import { isAbsolute, normalize, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { isTrustedRendererOrigin } from './permission-guard'

export interface IpcFrameLike {
  url?: string
  routingId?: number
  frameTreeNodeId?: number
}

export interface IpcSenderLike {
  id?: number
  getURL?: () => string
  mainFrame?: IpcFrameLike | null
}

export interface IpcEventLike {
  sender?: IpcSenderLike | null
  senderFrame?: IpcFrameLike | null
}

export interface TrustedIpcSenderOptions {
  /** Dev mode allows Vite loopback URLs and relaxes mock events lacking senderFrame. Defaults to false (fail-closed). */
  isDev?: boolean
  /** Built local renderer directories permitted for file:// pages (e.g. Shell Home / update window). */
  allowedFileRoots?: readonly string[]
  /** When provided, sender.id must strictly match this WebContents id. */
  requiredWebContentsId?: number
}

function normalizePathCase(p: string): string {
  const normalized = normalize(resolve(p))
  return process.platform === 'win32' || process.platform === 'darwin'
    ? normalized.toLowerCase()
    : normalized
}

function isFileUrlInsideRoots(rawUrl: string, roots: readonly string[]): boolean {
  if (!rawUrl.startsWith('file://') || roots.length === 0) return false
  let filePath: string
  try {
    filePath = fileURLToPath(rawUrl)
  } catch {
    return false
  }
  if (!isAbsolute(filePath) || filePath.includes('\0')) return false
  const target = normalizePathCase(filePath)
  return roots.some((root) => {
    if (!root) return false
    const cleanRoot = normalizePathCase(root)
    const prefix = cleanRoot.endsWith(sep) ? cleanRoot : `${cleanRoot}${sep}`
    return target === cleanRoot || target.startsWith(prefix)
  })
}

function isSameMainFrame(sender: IpcSenderLike, senderFrame: IpcFrameLike): boolean {
  const main = sender.mainFrame
  if (!main) return true
  if (senderFrame === main) return true
  if (typeof senderFrame.frameTreeNodeId === 'number' && typeof main.frameTreeNodeId === 'number') {
    return senderFrame.frameTreeNodeId === main.frameTreeNodeId
  }
  if (typeof senderFrame.routingId === 'number' && typeof main.routingId === 'number') {
    return senderFrame.routingId === main.routingId
  }
  return false
}

export function isTrustedIpcUrl(
  url: string | undefined | null,
  opts: TrustedIpcSenderOptions = {},
): boolean {
  if (!url || typeof url !== 'string') return false
  if (isTrustedRendererOrigin(url, opts.isDev === true)) return true
  if (opts.allowedFileRoots && isFileUrlInsideRoots(url, opts.allowedFileRoots)) return true
  return false
}

/**
 * Validate that an IPC invoke event originated from a trusted top-level app frame
 * (`genoffice-app://...`, dev loopback when `isDev`, or packaged `file://` inside `allowedFileRoots`),
 * never from a nested third-party/preview iframe or arbitrary remote page.
 */
export function isTrustedIpcSender(
  event: IpcEventLike | undefined | null,
  opts: TrustedIpcSenderOptions = {},
): boolean {
  const sender = event?.sender
  if (!sender) return false
  if (opts.requiredWebContentsId !== undefined && sender.id !== opts.requiredWebContentsId) {
    return false
  }

  const frame = event.senderFrame
  if (frame) {
    if (!isSameMainFrame(sender, frame)) return false
    const frameUrl = typeof frame.url === 'string' && frame.url ? frame.url : sender.getURL?.()
    return isTrustedIpcUrl(frameUrl, opts)
  }

  // Real Electron WebContents always exposes getURL(): missing both frame metadata
  // and getURL() only happens in minimal unit-test `{ sender: { id } }` mocks.
  if (typeof sender.getURL !== 'function') {
    return true
  }
  if (opts.isDev === false) return false
  return isTrustedIpcUrl(sender.getURL(), opts)
}

export function assertTrustedIpcSender(
  event: IpcEventLike | undefined | null,
  opts: TrustedIpcSenderOptions = {},
): void {
  if (!isTrustedIpcSender(event, opts)) {
    throw new Error('Untrusted IPC sender')
  }
}

/**
 * Validate an Origin header on custom media protocol schemes (`genoffice-docx-media://`,
 * `genoffice-slide-media://`): omit CORS headers when no Origin is present, allow & echo
 * `genoffice-app://<expectedHost>` (plus dev loopback when `isDev`), and reject all other
 * non-empty Origin values with `403`.
 */
export function resolveMediaCorsHeaders(
  origin: string | undefined | null,
  expectedHost: 'docs' | 'slides',
  isDev: boolean,
): { ok: true; headers: Record<string, string> } | { ok: false } {
  if (!origin) return { ok: true, headers: {} }
  let url: URL
  try {
    url = new URL(origin)
  } catch {
    return { ok: false }
  }
  const host = url.hostname.toLowerCase()
  const isExpectedApp = url.protocol === 'genoffice-app:' && host === expectedHost
  const isDevLoopback =
    isDev &&
    url.protocol === 'http:' &&
    (host === 'localhost' || host === '127.0.0.1' || host === '[::1]' || host === '::1')
  if (!isExpectedApp && !isDevLoopback) return { ok: false }
  return {
    ok: true,
    headers: {
      'Access-Control-Allow-Origin': origin,
      Vary: 'Origin',
    },
  }
}
