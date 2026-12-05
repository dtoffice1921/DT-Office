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
} from '../src/hidden-print-guard'

describe('hidden-print-guard', () => {
  it('builds strict print CSP disabling scripts, connections, objects, and frames', () => {
    const csp = buildStrictPrintCsp({
      allowScripts: false,
      allowPublicRemote: false,
      assetSchemes: ['html-asset:'],
    } as any)
    expect(csp).toContain("script-src 'none'")
    expect(csp).toContain("connect-src 'none'")
    expect(csp).toContain("object-src 'none'")
    expect(csp).toContain("frame-src 'none'")
    expect(csp).toContain('html-asset:')
  })

  it('injects CSP meta tag before any document script', () => {
    const csp = buildStrictPrintCsp({ allowScripts: false })
    const raw = '<!doctype html><html><head><script>alert(1)</script></head><body>Hi</body></html>'
    const out = injectPrintCspMeta(raw, csp)
    const metaIdx = out.indexOf('http-equiv="Content-Security-Policy"')
    const scriptIdx = out.indexOf('<script>')
    expect(metaIdx).toBeGreaterThan(-1)
    expect(metaIdx).toBeLessThan(scriptIdx)
  })

  it('blocks network, localhost, private IPs, and out-of-temp file:// URLs', () => {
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
        allowPublicRemote: false,
      }
      expect(isAllowedHiddenRequestUrl(pathToFileURL(insideFile).href, policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('data:image/png;base64,AAAA', policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('html-asset://local/tmp/a.png', policy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('about:blank', policy)).toBe(true)

      // Attack cases
      expect(isAllowedHiddenRequestUrl('http://127.0.0.1:3093/mcp', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('http://localhost:8080/exfil', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('https://evil.example/steal', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('file:///etc/passwd', policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl(pathToFileURL(outsideFile).href, policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl(pathToFileURL(escapeLink).href, policy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('javascript:alert(1)', policy)).toBe(false)

      // Even when public remote assets are allowed, loopback/metadata/private nets stay blocked
      const remotePolicy = { allowedTempDir: tempDir, allowPublicRemote: true }
      expect(isAllowedHiddenRequestUrl('https://cdn.example.com/a.png', remotePolicy)).toBe(true)
      expect(isAllowedHiddenRequestUrl('http://169.254.169.254/latest/meta-data', remotePolicy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('http://[::1]:3000/', remotePolicy)).toBe(false)
      expect(isAllowedHiddenRequestUrl('http://127.0.0.1:3093/', remotePolicy)).toBe(false)
    } finally {
      rmSync(tempDir, { recursive: true, force: true })
      rmSync(outsideDir, { recursive: true, force: true })
    }
  })

  it('auto-dismisses JS dialogs via CDP and blocks unexpected navigations', () => {
    let beforeReq: ((details: any, cb: (r: any) => void) => void) | undefined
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

    const guard = hardenHiddenPrintWebContents(wc, { allowPublicRemote: false })
    expect(wc.setWindowOpenHandler).toHaveBeenCalled()
    expect(sendCommand).toHaveBeenCalledWith('Page.enable')

    cdpMsg?.({}, 'Page.javascriptDialogOpening')
    expect(sendCommand).toHaveBeenCalledWith('Page.handleJavaScriptDialog', { accept: false })

    const ev = { preventDefault: vi.fn() }
    navHandler?.(ev, 'http://127.0.0.1:3093/')
    expect(ev.preventDefault).toHaveBeenCalled()

    const cb = vi.fn()
    beforeReq?.({ url: 'http://localhost:1234/', webContentsId: 42 }, cb)
    expect(cb).toHaveBeenCalledWith({ cancel: true })

    guard.dispose()
  })
})
