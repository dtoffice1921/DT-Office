import { RENDERER_SCHEME } from './renderer-scheme'

const TRUSTED_RENDERER_HOSTS = new Set([
  'docs',
  'sheets',
  'slides',
  'pdf',
  'markdown',
  'html',
  'help',
])

const LOOPBACK_HOSTS = new Set(['localhost', '127.0.0.1', '[::1]', '::1'])

const ALWAYS_ALLOWED_PERMISSIONS = new Set([
  'display-capture',
  'clipboard-read',
  'clipboard-sanitized-write',
])

export interface PermissionDetailsLike {
  mediaTypes?: readonly string[]
  mediaType?: string
  requestingUrl?: string
}

export interface PermissionWebContentsLike {
  getURL?: () => string
}

export interface PermissionSessionLike {
  setPermissionCheckHandler?: (
    handler:
      | ((
          webContents: PermissionWebContentsLike | null,
          permission: string,
          requestingOrigin: string,
          details: PermissionDetailsLike,
        ) => boolean)
      | null,
  ) => void
  setPermissionRequestHandler?: (
    handler:
      | ((
          webContents: PermissionWebContentsLike,
          permission: string,
          callback: (permissionGranted: boolean) => void,
          details: PermissionDetailsLike,
        ) => void)
      | null,
  ) => void
}

const guardedSessions = new WeakSet<object>()

/**
 * Only built-in app renderer origins (`genoffice-app://<module>/...`, plus
 * loopback Vite servers in dev) are trusted for browser-level permissions.
 * Sandboxed preview iframes (`html-preview://`), local `file://` print windows,
 * and remote web origins are untrusted.
 */
export function isTrustedRendererOrigin(
  originOrUrl: string | undefined | null,
  allowDevLoopback = false,
): boolean {
  if (!originOrUrl || typeof originOrUrl !== 'string') return false
  let url: URL
  try {
    url = new URL(originOrUrl)
  } catch {
    return false
  }
  if (url.protocol === `${RENDERER_SCHEME}:`) {
    return TRUSTED_RENDERER_HOSTS.has(url.hostname.toLowerCase())
  }
  if (allowDevLoopback && url.protocol === 'http:') {
    return LOOPBACK_HOSTS.has(url.hostname.toLowerCase())
  }
  return false
}

export function isAllowedSessionPermission(
  permission: string,
  originOrUrl: string | undefined | null,
  details: PermissionDetailsLike | undefined,
  allowDevLoopback: boolean,
  isCheck = false,
): boolean {
  if (!isTrustedRendererOrigin(originOrUrl, allowDevLoopback)) return false
  if (ALWAYS_ALLOWED_PERMISSIONS.has(permission)) return true
  if (permission === 'media') {
    if (Array.isArray(details?.mediaTypes)) {
      return details.mediaTypes.length > 0 && details.mediaTypes.every((t) => t === 'audio')
    }
    if (isCheck) {
      return (
        details?.mediaType === undefined ||
        details.mediaType === 'audio' ||
        details.mediaType === 'unknown'
      )
    }
    return details?.mediaType === 'audio'
  }
  return false
}

/**
 * Install default-deny permission check and request handlers on an Electron
 * session. Safe to call multiple times on the same session and resilient to
 * minimal session mocks in unit tests.
 */
export function installSessionPermissionGuard(
  targetSession: PermissionSessionLike | undefined | null,
  options: { isDev: boolean },
): void {
  if (!targetSession || typeof targetSession !== 'object') return
  if (guardedSessions.has(targetSession)) return
  guardedSessions.add(targetSession)

  targetSession.setPermissionCheckHandler?.((wc, permission, requestingOrigin, details) =>
    isAllowedSessionPermission(
      permission,
      requestingOrigin || wc?.getURL?.(),
      details,
      options.isDev,
      true,
    ),
  )

  targetSession.setPermissionRequestHandler?.((wc, permission, callback, details) => {
    const origin = details?.requestingUrl || wc?.getURL?.()
    callback(isAllowedSessionPermission(permission, origin, details, options.isDev, false))
  })
}
