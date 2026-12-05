import { mkdtempSync, symlinkSync, writeFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { describe, expect, it, vi } from 'vitest'
import {
  buildStrictPrintCsp,
  hardenHiddenPrintWebContents,
  injectPrintCspMeta,
  isAllowedHiddenRequestUrl,
  isAllowedRedirectLocation,
} from '../src/hidden-print-guard'

describe('hidden-print-guard', () => {
  it('keeps script-src none while allowing public https images, styles, and fonts when enabled', () => {
    const csp = buildStrictPrintCsp({
      allowScripts: false,
      allowPublicHttps: true,
      assetSchemes: ['html-asset:'],
    })
    expect(csp).toContain("script-src 'none'")
    expect(csp).toContain("connect-src 'none'")
    expect(csp).toContain("object-src 'none'")
    expect(csp).toContain("frame-src 'none'")
    expect(csp).toContain('img-src data: blob: file: https: html-asset:')
    expect(csp).toContain('style-src \'unsafe-inline\' file: data: https: html-asset:')
    expect(csp).toContain('font-src data: file: https: html-asset:')
  })

  it('injects CSP meta tag before any document script', () => {
    const csp = buildStrictPrintCsp({ allowScripts: false, allowPublicHttps: true })
    const raw = '<!doctype html><html><head><script>alert(1)</script></head><body>Hi</body></html>'
    const out = injectPrintCspMeta(raw, csp)
    const metaIdx = out.indexOf('http-equiv="Content-Security-Policy"')
    const scriptIdx = out.indexOf('<script>')
    expect(metaIdx).toBeGreaterThan(-1)
    expect(metaIdx).toBeLessThan(scriptIdx)
  })

  it('allows public https while blocking http, localhost, private/metadata IPs, IPv6 loopback, and out-of-temp file://', () => {
    const tempDir = mkdtempSync(join(tmpdir(), 'print-guard-'))
    const insideFile = join(tempDir, 'print.html')
    writeFileSync(insideFile, '<p>ok</p>')
    const outsideDir = mkdtempSync(join(tmpdir(), 'print-outside-'))
    const outsideFile = join(outsideDir, 'secret.txt')
    writeFileSync(outsideFile, 'secret')
    const escapeLink = join(tempDir, 'escape.txt')
    symlinkSync(outsideFile, escapeLink)

    try {
      const policy = {
        allowedTempDir: tempDir,
        allowedSchemes: ['html-asset:'],
        allowPublicHttps: true,
      }
      // Allowed targets
      expect(isAllowedHiddenRequestUrl(pathToFileURL(insideFile).href, policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('data:image/png;base64,AAAA', policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('html-asset://local/tmp/a.png', policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('about:blank', policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('https://cdn.example.com/chart.png', policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('https://fonts.gstatic.com/s/inter.woff2', policy)).toBe(
        true,
      )

      // Blocked targets: plain http, localhost, .local/.internal, private/loopback/metadata IPs, IPv6
      expect(isAllowedHiddenRequestUrl('http://cdn.example.com/chart.png', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('http://127.0.0.1:3093/mcp', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://127.0.0.1:3093/mcp', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://localhost:8080/exfil', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://printer.local/status', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://api.internal/secret', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://10.0.0.5/intranet.png', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://172.16.0.10/intranet.png', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://192.168.1.1/router.png', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://169.254.169.254/latest/meta-data', policy)).toBe(
        false,
      )
      expect(isAllowedHiddenRequestUrl('https://[::1]:3000/', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://[fc00::1]/', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://[fe80::1]/', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('file:///etc/passwd', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl(pathToFileURL(outsideFile).href, policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl(pathToFileURL(escapeLink).href, policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('javascript:alert(1)', policy)).toBe(false)

      // Redirect checks
      expect(
        isAllowedRedirectLocation(
          'https://cdn.example.com/img.png',
          { Location: 'https://assets.example.com/img.png' },
          policy,
        ),
      ).toBe(true)
      expect(
        isAllowedRedirectLocation(
          'https://cdn.example.com/img.png',
          { Location: 'http://127.0.0.1:3093/mcp' },
          policy,
        ),
      ).toBe(false)
      expect(
        isAllowedRedirectLocation(
          'https://cdn.example.com/img.png',
          { location: 'https://169.254.169.254/latest/meta-data' },
          policy,
        ),
      ).toBe(false)
      expect(
        isAllowedRedirectLocation(
          'https://cdn.example.com/img.png',
          { Location: 'https://[::1]/admin' },
          policy,
        ),
      ).toBe(false)
      expect(
        isAllowedRedirectLocation(
          'https://cdn.example.com/img.png',
          { Location: 'http://cdn.example.com/downgrade.png' },
          policy,
        ),
      ).toBe(false)
    } finally {
      rmSync(tempDir, { recursive: true, force: true })
      rmSync(outsideDir, { recursive: true, force: true })
    }
  })

  it('auto-dismisses JS dialogs via CDP, blocks unexpected navigations, and cancels invalid 3xx redirects', () => {
    let beforeReq: ((details: any, cb: (r: any) => void) => void) | undefined
    let headersReceived: ((details: any, cb: (r: any) => void) => void) | undefined
    let navHandler: ((event: any, url: string) => void) | undefined
    let cdpMsg: ((_e: unknown, method: string) => void) | undefined
    const sendCommand = vi.fn(async () => ({}))
    const wc = {
      id: 42,
      session: {
        webRequest: {
          onBeforeRequest: (fn: any) => {
            beforeReq = fn
          },
          onHeadersReceived: (fn: any) => {
            headersReceived = fn
          },
        },
      },
      debugger: {
        attach: vi.fn(),
        on: (_evt: 'message', fn: any) => {
          cdpMsg = fn
        },
        sendCommand,
      },
      setWindowOpenHandler: vi.fn(),
      on: (evt: string, fn: any) => {
        if (evt === 'will-navigate') navHandler = fn
      },
      once: vi.fn(),
    }

    const guard = hardenHiddenPrintWebContents(wc, { allowPublicHttps: true })
    expect(wc.setWindowOpenHandler).toHaveBeenCalled()
    expect(sendCommand).toHaveBeenCalledWith('Page.enable')

    cdpMsg?.({}, 'Page.javascriptDialogOpening')
    expect(sendCommand).toHaveBeenCalledWith('Page.handleJavaScriptDialog', { accept: false })

    const ev = { preventDefault: vi.fn() }
    navHandler?.(ev, 'https://127.0.0.1:3093/')
    expect(ev.preventDefault).toHaveBeenCalled()

    const cbReq = vi.fn()
    beforeReq?.({ url: 'https://cdn.example.com/a.png', webContentsId: 42 }, cbReq)
    expect(cbReq).toHaveBeenCalledWith({ cancel: false })

    const cbBlocked = vi.fn()
    beforeReq?.({ url: 'https://192.168.1.1/a.png', webContentsId: 42 }, cbBlocked)
    expect(cbBlocked).toHaveBeenCalledWith({ cancel: true })

    const cbRedir = vi.fn()
    headersReceived?.(
      {
        url: 'https://cdn.example.com/a.png',
        statusCode: 302,
        responseHeaders: { Location: 'https://10.0.0.1/internal' },
        webContentsId: 42,
      },
      cbRedir,
    )
    expect(cbRedir).toHaveBeenCalledWith({ cancel: true })

    guard.dispose()
  })
})
