// @vitest-environment jsdom
import { createElement, createRef } from 'react'
import { createRoot } from 'react-dom/client'
import { act } from 'react'
import { describe, expect, it } from 'vitest'
import { safeExternalUrl } from '@dtoffice/electron-utils'
import { PreviewFrame, type PreviewFrameHandle } from '../src/renderer/preview/PreviewFrame'
import { LocaleProvider } from '../src/renderer/i18n/locale'
import inspectorSource from '../src/renderer/preview/inspector.js?raw'

describe('HTML PreviewFrame malicious script isolation', () => {
  it('rejects forged MessageChannel handshakes and window.postMessage commands from untrusted scripts', async () => {
    ;(window as unknown as { htmlApi?: unknown }).htmlApi = {
      onLanguageChanged: () => () => {},
    }
    const received: unknown[] = []
    const host = document.createElement('div')
    document.body.appendChild(host)
    const ref = createRef<PreviewFrameHandle>()
    const root = createRoot(host)

    await act(async () => {
      root.render(
        createElement(
          LocaleProvider,
          { initial: 'en' },
          createElement(PreviewFrame, {
            ref,
            url: 'html-preview://view-1/',
            nonce: 1,
            token: 'secret-isolated-token',
            version: 7,
            zoom: 100,
            onMessage: (msg) => received.push(msg),
          }),
        ),
      )
    })

    const iframe = host.querySelector('iframe')!
    const iframeWin = iframe.contentWindow as unknown as Window

    // 1. Malicious page script tries to steal/hijack MessageChannel using wrong/guessed token
    const attackerChannel = new MessageChannel()
    await act(async () => {
      window.dispatchEvent(
        new MessageEvent('message', {
          source: iframeWin,
          data: { type: 'gx:channel-init', token: 'guessed-token' },
          ports: [attackerChannel.port2],
        }),
      )
    })
    attackerChannel.port1.postMessage({
      type: 'gx:htmlEditCommit',
      version: 7,
      token: 'guessed-token',
      sid: 1,
      html: '<p>hijacked</p>',
    })

    // 2. Malicious page script tries raw window.postMessage directly without a bound port
    await act(async () => {
      window.dispatchEvent(
        new MessageEvent('message', {
          source: iframeWin,
          data: { type: 'gx:htmlEditCommit', version: 7, sid: 1, html: '<p>forged</p>' },
        }),
      )
      window.dispatchEvent(
        new MessageEvent('message', {
          source: iframeWin,
          data: { type: 'gx:navigateBlocked', version: 7, href: 'https://evil.test' },
        }),
      )
    })

    await new Promise((r) => setTimeout(r, 20))
    expect(received).toEqual([])

    // 3. Trusted Isolated World performs handshake with real token and sends over bound port
    const trustedChannel = new MessageChannel()
    await act(async () => {
      window.dispatchEvent(
        new MessageEvent('message', {
          source: iframeWin,
          data: { type: 'gx:channel-init', token: 'secret-isolated-token' },
          ports: [trustedChannel.port2],
        }),
      )
    })

    // After port binds, attacker's forged window.postMessage even WITH leaked/forged shape is ignored,
    // and forged message on trusted port without token is rejected
    await act(async () => {
      window.dispatchEvent(
        new MessageEvent('message', {
          source: iframeWin,
          data: {
            type: 'gx:htmlEditCommit',
            version: 7,
            token: 'secret-isolated-token',
            sid: 1,
            html: '<p>window-bypass</p>',
          },
        }),
      )
      trustedChannel.port1.postMessage({
        type: 'gx:ready',
        version: 7,
        token: 'secret-isolated-token',
        title: 'OK',
        docHeight: 500,
      })
    })

    await new Promise((r) => setTimeout(r, 20))
    expect(received).toEqual([
      {
        type: 'gx:ready',
        version: 7,
        token: 'secret-isolated-token',
        title: 'OK',
        docHeight: 500,
      },
    ])

    trustedChannel.port1.close()
    attackerChannel.port1.close()
    await act(async () => {
      root.unmount()
    })
    host.remove()
  })

  it('filters external link schemes in Present/Preview to http, https, and mailto only', () => {
    const opts = { allowedProtocols: ['http:', 'https:', 'mailto:'] as const }
    expect(safeExternalUrl('https://example.com/docs', opts)).toBe('https://example.com/docs')
    expect(safeExternalUrl('http://example.com', opts)).toBe('http://example.com')
    expect(safeExternalUrl('mailto:user@example.com', opts)).toBe('mailto:user@example.com')

    expect(safeExternalUrl('javascript:alert(1)', opts)).toBeNull()
    expect(safeExternalUrl('file:///etc/passwd', opts)).toBeNull()
    expect(safeExternalUrl('data:text/html,<script>alert(1)</script>', opts)).toBeNull()
    expect(safeExternalUrl('vbscript:msgbox(1)', opts)).toBeNull()
  })

  it('prevents malicious main-world script inside iframe from sniffing gx:channel-init or port2', () => {
    // Malicious script installs a window message listener inside the iframe before inspector runs
    const capturedByMaliciousScript: unknown[] = []
    const maliciousListener = (ev: MessageEvent) => {
      capturedByMaliciousScript.push(ev.data)
    }
    window.addEventListener('message', maliciousListener)

    // Inspector sends handshake upward to window.parent (never to the iframe's own window)
    const parentPosted: Array<{ data: unknown; ports: MessagePort[] }> = []
    const fakeParent = {
      postMessage(data: unknown, _targetOrigin: string, transfer?: Transferable[]) {
        parentPosted.push({ data, ports: (transfer ?? []) as MessagePort[] })
      },
    }
    const fn = new Function(
      'window',
      'document',
      inspectorSource.replace('__GX_TOKEN__', 'isolated-tok-99'),
    )
    const docProxy = new Proxy(document, {
      get(target, prop) {
        if (prop === 'currentScript') return null
        const val = Reflect.get(target, prop)
        return typeof val === 'function' ? val.bind(target) : val
      },
    })
    const winProxy = new Proxy(window, {
      get(target, prop) {
        if (prop === 'parent') return fakeParent
        const val = Reflect.get(target, prop)
        return typeof val === 'function' ? val.bind(target) : val
      },
    })

    fn(winProxy, docProxy)

    window.removeEventListener('message', maliciousListener)
    // Untrusted main-world listener inside iframe captured nothing
    expect(capturedByMaliciousScript).toEqual([])
    // Parent received exactly one handshake with port2 and the secret token
    expect(parentPosted).toHaveLength(1)
    expect(parentPosted[0]!.data).toEqual({ type: 'gx:channel-init', token: 'isolated-tok-99' })
    expect(parentPosted[0]!.ports).toHaveLength(1)
    parentPosted[0]!.ports[0]?.close()
  })
})
