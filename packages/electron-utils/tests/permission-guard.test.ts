import { describe, expect, it, vi } from 'vitest'
import {
  installSessionPermissionGuard,
  isAllowedSessionPermission,
  isTrustedRendererOrigin,
} from '../src/permission-guard'

describe('permission-guard', () => {
  it('accepts built-in genoffice-app origins and rejects preview/file/remote origins', () => {
    expect(isTrustedRendererOrigin('genoffice-app://slides/index.html', false)).toBe(true)
    expect(isTrustedRendererOrigin('genoffice-app://docs/index.html', false)).toBe(true)
    expect(isTrustedRendererOrigin('genoffice-app://unknown-host/index.html', false)).toBe(false)
    expect(isTrustedRendererOrigin('html-preview://view-1/', true)).toBe(false)
    expect(isTrustedRendererOrigin('html-asset://local/tmp/a.png', true)).toBe(false)
    expect(isTrustedRendererOrigin('file:///tmp/print.html', true)).toBe(false)
    expect(isTrustedRendererOrigin('https://evil.example/page.html', true)).toBe(false)
    expect(isTrustedRendererOrigin('http://localhost:5175/', false)).toBe(false)
    expect(isTrustedRendererOrigin('http://localhost:5175/', true)).toBe(true)
  })

  it('allows only audio media, display-capture, and clipboard from trusted origins', () => {
    const trusted = 'genoffice-app://slides/index.html'
    expect(
      isAllowedSessionPermission('media', trusted, { mediaTypes: ['audio'] }, false, false),
    ).toBe(true)
    expect(
      isAllowedSessionPermission('media', trusted, { mediaTypes: ['video'] }, false, false),
    ).toBe(false)
    expect(
      isAllowedSessionPermission(
        'media',
        trusted,
        { mediaTypes: ['audio', 'video'] },
        false,
        false,
      ),
    ).toBe(false)
    expect(isAllowedSessionPermission('media', trusted, {}, false, false)).toBe(false)
    expect(isAllowedSessionPermission('display-capture', trusted, {}, false, false)).toBe(true)
    expect(isAllowedSessionPermission('clipboard-read', trusted, {}, false, false)).toBe(true)
    expect(isAllowedSessionPermission('geolocation', trusted, {}, false, false)).toBe(false)
    expect(isAllowedSessionPermission('notifications', trusted, {}, false, false)).toBe(false)
    expect(isAllowedSessionPermission('openExternal', trusted, {}, false, false)).toBe(false)
    expect(isAllowedSessionPermission('hid', trusted, {}, false, false)).toBe(false)
  })

  it('denies all permissions from untrusted origins', () => {
    for (const bad of ['html-preview://view-2/', 'file:///Users/a/evil.html', 'https://x.test']) {
      expect(
        isAllowedSessionPermission('media', bad, { mediaTypes: ['audio'] }, true, false),
      ).toBe(false)
      expect(isAllowedSessionPermission('display-capture', bad, {}, true, false)).toBe(false)
      expect(isAllowedSessionPermission('clipboard-read', bad, {}, true, false)).toBe(false)
    }
  })

  it('installs check and request handlers onto a session', () => {
    let checkHandler: ((...args: any[]) => boolean) | null = null
    let requestHandler: ((...args: any[]) => void) | null = null
    const sess = {
      setPermissionCheckHandler: vi.fn((fn) => {
        checkHandler = fn
      }),
      setPermissionRequestHandler: vi.fn((fn) => {
        requestHandler = fn
      }),
    }
    installSessionPermissionGuard(sess, { isDev: false })
    // idempotent on the same session
    installSessionPermissionGuard(sess, { isDev: false })
    expect(sess.setPermissionCheckHandler).toHaveBeenCalledTimes(1)
    expect(sess.setPermissionRequestHandler).toHaveBeenCalledTimes(1)

    expect(
      checkHandler!(null, 'media', 'genoffice-app://slides/index.html', { mediaType: 'audio' }),
    ).toBe(true)
    expect(
      checkHandler!(null, 'geolocation', 'genoffice-app://slides/index.html', {}),
    ).toBe(false)

    const cb = vi.fn()
    requestHandler!(
      { getURL: () => 'html-preview://view-1/' },
      'media',
      cb,
      { mediaTypes: ['audio'] },
    )
    expect(cb).toHaveBeenCalledWith(false)
  })
})
