import { describe, expect, it } from 'vitest'
import { isFromInspector, isInspectorHandshake } from '../src/renderer/preview/inspector-protocol'
import { buildParseMap } from '../src/renderer/document/parse-map'
import { instrumentForPreview } from '../src/renderer/preview/instrument'

describe('isFromInspector', () => {
  it('accepts well-formed inspector messages', () => {
    expect(isFromInspector({ type: 'gx:ready', version: 3, title: 't', docHeight: 10 })).toBe(true)
    expect(isFromInspector({ type: 'gx:zoom', version: 1, delta: 5 })).toBe(true)
    expect(
      isFromInspector(
        { type: 'gx:htmlEditCommit', version: 2, token: 'sec-123', sid: 1, html: '<p>x</p>' },
        'sec-123',
      ),
    ).toBe(true)
  })

  it('rejects forged or malformed shapes and mismatched secret tokens', () => {
    expect(isFromInspector(null)).toBe(false)
    expect(isFromInspector('gx:ready')).toBe(false)
    // Unknown tag, even with the gx: prefix.
    expect(isFromInspector({ type: 'gx:evil', version: 1 })).toBe(false)
    // Version is required and numeric (the App matches it against live parse maps).
    expect(isFromInspector({ type: 'gx:ready', title: 't' })).toBe(false)
    expect(isFromInspector({ type: 'gx:ready', version: '3' })).toBe(false)
    expect(isFromInspector({ type: 'gx:ready', version: Number.NaN })).toBe(false)
    // Forged message from untrusted page script missing or mismatching token
    expect(
      isFromInspector(
        { type: 'gx:htmlEditCommit', version: 1, sid: 1, html: '<p>pwn</p>' },
        'sec-123',
      ),
    ).toBe(false)
    expect(
      isFromInspector(
        { type: 'gx:navigateBlocked', version: 1, token: 'wrong', href: 'https://evil.test' },
        'sec-123',
      ),
    ).toBe(false)
  })

  it('validates MessageChannel handshake token strictly', () => {
    expect(isInspectorHandshake({ type: 'gx:channel-init', token: 'tok-abc' }, 'tok-abc')).toBe(
      true,
    )
    expect(isInspectorHandshake({ type: 'gx:channel-init', token: 'wrong' }, 'tok-abc')).toBe(
      false,
    )
    expect(isInspectorHandshake({ type: 'gx:channel-init', token: '' }, 'tok-abc')).toBe(false)
    expect(isInspectorHandshake({ type: 'gx:ready', token: 'tok-abc' }, 'tok-abc')).toBe(false)
  })

  it('separates untrusted document markup from inspector script when inspectorSource is empty', () => {
    const html = '<html><body><script>alert(1)</script><p>hi</p></body></html>'
    const out = instrumentForPreview(html, buildParseMap(html, 1), '')
    expect(out).not.toContain('data-gx-inspector')
    expect(out).toContain('data-gx-sid=')
  })
})
