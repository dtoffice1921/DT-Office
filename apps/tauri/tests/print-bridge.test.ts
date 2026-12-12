import { describe, expect, it, vi } from 'vitest'
import { installPrintBridge, serializePrintDocument } from '../src/compat/print-bridge'

describe('print bridge', () => {
  it('routes an iframe print() to the native print path and fires afterprint', async () => {
    const print = vi.fn<(html: string) => Promise<unknown>>().mockResolvedValue({ ok: true })
    installPrintBridge(document, print)

    const frame = document.createElement('iframe')
    document.body.appendChild(frame)
    const doc = frame.contentDocument!
    doc.body.innerHTML = '<p>Xin chào</p>'
    const style = doc.createElement('style')
    style.textContent = '@page { margin: 0.6in; }'
    doc.head.appendChild(style)
    frame.dispatchEvent(new Event('load'))

    const after = new Promise<void>((resolve) =>
      frame.contentWindow!.addEventListener('afterprint', () => resolve()),
    )
    frame.contentWindow!.print()
    await after

    expect(print).toHaveBeenCalledTimes(1)
    const html = print.mock.calls[0][0]
    expect(html.startsWith('<!DOCTYPE html>')).toBe(true)
    expect(html).toContain('<p>Xin chào</p>')
    expect(html).toContain('@page { margin: 0.6in; }')
    frame.remove()
  })

  it('still fires afterprint when printing fails', async () => {
    const print = vi.fn<(html: string) => Promise<unknown>>().mockRejectedValue(new Error('no'))
    const errors = vi.spyOn(console, 'error').mockImplementation(() => {})
    installPrintBridge(document, print)
    const frame = document.createElement('iframe')
    document.body.appendChild(frame)
    frame.dispatchEvent(new Event('load'))
    const after = new Promise<void>((resolve) =>
      frame.contentWindow!.addEventListener('afterprint', () => resolve()),
    )
    frame.contentWindow!.print()
    await after
    expect(errors).toHaveBeenCalled()
    errors.mockRestore()
    frame.remove()
  })

  it('keeps other styles when serializing', () => {
    const doc = document.implementation.createHTMLDocument('t')
    doc.head.innerHTML = '<style>body { color: black; }</style>'
    expect(serializePrintDocument(doc)).toContain('body { color: black; }')
  })
})
