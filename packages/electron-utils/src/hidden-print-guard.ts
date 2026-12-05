import { realpathSync } from 'node:fs'
import { resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { isBlockedAddress } from './safe-remote-url'

const BLOCKED_HOST_SUFFIXES = ['.localhost', '.local', '.internal'] as const
const INLINE_SAFE_SCHEMES = new Set(['data:', 'blob:', 'about:'])

export interface PrintCspOptions {
  allowScripts?: boolean
  allowRemoteImages?: boolean
  assetSchemes?: readonly string[]
}

export interface HiddenRequestPolicy {
  allowedTempDir?: string
  allowedSchemes?: readonly string[]
  allowPublicRemote?: boolean
}

export interface HiddenPrintWebRequestLike {
  onBeforeRequest: (
    listener: (
      details: { url: string; webContentsId?: number },
      callback: (response: { cancel?: boolean }) => void,
    ) => void,
  ) => void
}

export interface HiddenPrintDebuggerLike {
  attach: (protocolVersion?: string) => void
  on: (event: 'message', listener: (_event: unknown, method: string) => void) => void
  sendCommand: (method: string, commandParams?: Record<string, unknown>) => Promise<unknown>
  isAttached?: () => boolean
}

export interface HiddenPrintWebContentsLike {
  id: number
  session?: { webRequest?: HiddenPrintWebRequestLike }
  debugger?: HiddenPrintDebuggerLike
  setWindowOpenHandler?: (handler: (details: { url: string }) => { action: 'deny' }) => void
  on?: ((
    event: 'will-navigate',
    listener: (event: { preventDefault: () => void }, url: string) => void,
  ) => unknown) &
    ((
      event: 'will-prevent-unload',
      listener: (event: { preventDefault: () => void }) => void,
    ) => unknown)
  once?: (event: 'destroyed', listener: () => void) => unknown
}

const sessionPolicies = new WeakMap<object, Map<number, HiddenRequestPolicy>>()

function safeRealpath(path: string): string {
  try {
    return realpathSync(path)
  } catch {
    return resolve(path)
  }
}

function isContainedInDir(targetPath: string, rootDir: string): boolean {
  const realRoot = safeRealpath(rootDir)
  const realTarget = safeRealpath(targetPath)
  const prefix = realRoot.endsWith(sep) ? realRoot : `${realRoot}${sep}`
  return realTarget === realRoot || realTarget.startsWith(prefix)
}

function isLocalOrPrivateHost(hostname: string): boolean {
  const clean = hostname
    .replace(/^\[|\]$/g, '')
    .toLowerCase()
    .replace(/\.+$/, '')
  if (!clean || clean === 'localhost') return true
  if (BLOCKED_HOST_SUFFIXES.some((suffix) => clean.endsWith(suffix))) return true
  if (/^[0-9.]+$/.test(clean) || clean.includes(':')) {
    return isBlockedAddress(clean)
  }
  return false
}

/**
 * Build a strict Content-Security-Policy string for hidden file:// print and
 * export windows. Disables authored scripts, outbound XHR/fetch/WebSocket
 * connections, plugins, frames, and form submissions by default.
 */
export function buildStrictPrintCsp(options: PrintCspOptions = {}): string {
  const assets = (options.assetSchemes ?? []).map((s) => (s.endsWith(':') ? s : `${s}:`)).join(' ')
  const assetToken = assets ? ` ${assets}` : ''
  const scriptSrc = options.allowScripts
    ? `'unsafe-inline' 'unsafe-eval' file:${assetToken}`
    : `'none'`
  const imgSrc = options.allowRemoteImages
    ? `data: blob: file: https:${assetToken}`
    : `data: blob: file:${assetToken}`
  return [
    "default-src 'none'",
    `script-src ${scriptSrc}`,
    "connect-src 'none'",
    "object-src 'none'",
    "frame-src 'none'",
    "child-src 'none'",
    "worker-src 'none'",
    "form-action 'none'",
    `base-uri file:${assetToken}`,
    `style-src 'unsafe-inline' file: data:${assetToken}`,
    `img-src ${imgSrc}`,
    `font-src data: file:${assetToken}`,
  ].join('; ')
}

/**
 * Inject a `<meta http-equiv="Content-Security-Policy">` before any document
 * scripts so Chromium enforces it even when loading a local `file://` page.
 */
export function injectPrintCspMeta(html: string, csp: string): string {
  const escaped = csp.replace(/&/g, '&amp;').replace(/"/g, '&quot;')
  const meta = `<meta http-equiv="Content-Security-Policy" content="${escaped}">`
  const headMatch = /<head(?:\s[^>]*)?>/i.exec(html)
  if (headMatch) {
    const at = headMatch.index + headMatch[0].length
    return html.slice(0, at) + meta + html.slice(at)
  }
  const htmlMatch = /<html(?:\s[^>]*)?>/i.exec(html)
  if (htmlMatch) {
    const at = htmlMatch.index + htmlMatch[0].length
    return `${html.slice(0, at)}<head>${meta}</head>${html.slice(at)}`
  }
  const doctypeMatch = /^\s*<!doctype\b[^>]*>/i.exec(html)
  if (doctypeMatch) {
    const at = doctypeMatch.index + doctypeMatch[0].length
    return `${html.slice(0, at)}<head>${meta}</head>${html.slice(at)}`
  }
  return `<head>${meta}</head>${html}`
}

/** Decide whether a hidden print/export window may request or navigate to `rawUrl`. */
export function isAllowedHiddenRequestUrl(
  rawUrl: string,
  policy: HiddenRequestPolicy,
): boolean {
  let url: URL
  try {
    url = new URL(rawUrl)
  } catch {
    return false
  }
  if (INLINE_SAFE_SCHEMES.has(url.protocol)) return true
  if (policy.allowedSchemes?.some((s) => url.protocol === (s.endsWith(':') ? s : `${s}:`))) {
    return true
  }
  if (url.protocol === 'file:') {
    if (!policy.allowedTempDir) return false
    try {
      const filePath = fileURLToPath(url)
      return isContainedInDir(filePath, policy.allowedTempDir)
    } catch {
      return false
    }
  }
  if (url.protocol === 'http:' || url.protocol === 'https:') {
    if (!policy.allowPublicRemote) return false
    return !isLocalOrPrivateHost(url.hostname)
  }
  return false
}

/**
 * Lock down a hidden print/export `WebContents`:
 * - Deny window.open popups and unexpected navigations (`will-navigate`).
 * - Block loopback/private-network/remote network and out-of-temp `file://` reads.
 * - Auto-dismiss JS alert/confirm/prompt dialogs via CDP so `printToPDF` cannot hang.
 */
export function hardenHiddenPrintWebContents(
  wc: HiddenPrintWebContentsLike,
  initialPolicy: HiddenRequestPolicy,
  options: { attachDialogDismiss?: boolean } = {},
): { updateTempDir: (dir: string) => void; dispose: () => void } {
  const policy: HiddenRequestPolicy = { ...initialPolicy }

  wc.setWindowOpenHandler?.(() => ({ action: 'deny' }))
  wc.on?.('will-prevent-unload', (event: { preventDefault?: () => void }) => {
    event?.preventDefault?.()
  })
  wc.on?.('will-navigate', (event: { preventDefault?: () => void }, navUrl: string) => {
    if (!isAllowedHiddenRequestUrl(navUrl, policy)) {
      event?.preventDefault?.()
    }
  })

  const sess = wc.session
  const webRequest = sess?.webRequest
  let policyMap: Map<number, HiddenRequestPolicy> | undefined
  if (sess && webRequest) {
    policyMap = sessionPolicies.get(sess)
    if (!policyMap) {
      policyMap = new Map()
      sessionPolicies.set(sess, policyMap)
      const mapRef = policyMap
      webRequest.onBeforeRequest((details, callback) => {
        const entry =
          details.webContentsId !== undefined ? mapRef.get(details.webContentsId) : undefined
        if (!entry) {
          callback({})
          return
        }
        callback({ cancel: !isAllowedHiddenRequestUrl(details.url, entry) })
      })
    }
    policyMap.set(wc.id, policy)
  }

  let attachedHere = false
  if (options.attachDialogDismiss !== false && wc.debugger) {
    try {
      if (!wc.debugger.isAttached?.()) {
        wc.debugger.attach('1.3')
        attachedHere = true
      }
      wc.debugger.on('message', (_event, method) => {
        if (method === 'Page.javascriptDialogOpening') {
          void wc.debugger
            ?.sendCommand('Page.handleJavaScriptDialog', { accept: false })
            .catch(() => {})
        }
      })
      void wc.debugger.sendCommand('Page.enable').catch(() => {})
    } catch {
      /* Ignore if debugger is unavailable in tests or already attached */
    }
  }

  const dispose = (): void => {
    policyMap?.delete(wc.id)
    if (attachedHere && wc.debugger) {
      try {
        // detach if Electron exposes it
        ;(wc.debugger as unknown as { detach?: () => void }).detach?.()
      } catch {}
    }
  }
  wc.once?.('destroyed', dispose)

  return {
    updateTempDir: (dir: string) => {
      policy.allowedTempDir = dir
    },
    dispose,
  }
}
