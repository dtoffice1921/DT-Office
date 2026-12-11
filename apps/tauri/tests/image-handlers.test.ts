import { describe, expect, it, vi } from 'vitest'
import {
  createImageHandlers,
  decodeDataUrl,
  isSavableImageUrl,
  MAX_IMAGE_BYTES,
  suggestImageFileName,
} from '../src/compat/image-handlers'
import type { HandlerContext } from '../src/compat/ipc-renderer'

function context() {
  return {
    forwardInvoke: vi.fn<HandlerContext['forwardInvoke']>(async () => ({ ok: true, path: '/x' })),
    forwardSend: vi.fn<HandlerContext['forwardSend']>(),
    emitLocal: vi.fn<HandlerContext['emitLocal']>(),
    docPath: () => null,
  } satisfies HandlerContext
}

describe('image handlers', () => {
  it('names a saved picture after its URL or its type', () => {
    expect(suggestImageFileName('http://x/a/H%C3%ACnh.JPG?x=1', null)).toBe('Hình.JPG')
    expect(suggestImageFileName('data:image/jpeg;base64,AAAA', 'image/jpeg')).toBe('image.jpg')
    expect(suggestImageFileName('dto-asset://x/blob', 'image/webp; q=1')).toBe('image.webp')
    expect(suggestImageFileName('dto-asset://x/blob', null)).toBe('image.png')
  })

  it('refuses local file and script URLs', () => {
    expect(isSavableImageUrl('file:///etc/passwd')).toBe(false)
    expect(isSavableImageUrl('javascript:alert(1)')).toBe(false)
    expect(isSavableImageUrl('blob:abc')).toBe(false)
    expect(isSavableImageUrl('data:image/png;base64,AA==')).toBe(true)
  })

  it('decodes data URLs and stays within the budget', () => {
    expect(decodeDataUrl('data:image/png;base64,AQID')).toEqual({
      bytes: new Uint8Array([1, 2, 3]),
      mime: 'image/png',
    })
    expect(decodeDataUrl('data:image/svg+xml,%3Csvg%3E')?.bytes).toEqual(
      new TextEncoder().encode('<svg>'),
    )
    expect(decodeDataUrl('data:text/plain,100%')).toBeNull()
    expect(decodeDataUrl('data:;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;')).toBeNull()
    const huge = 'data:image/png;base64,' + 'A'.repeat(Math.ceil((MAX_IMAGE_BYTES * 4) / 3) + 4)
    expect(decodeDataUrl(huge)).toBeNull()
  })

  it('hands the bytes of a data URL picture to the save dialog', async () => {
    const ctx = context()
    const answer = await createImageHandlers(document)['docs:save-image-as']!(ctx, [
      'data:image/gif;base64,R0lGODlh',
    ])
    expect(answer).toEqual({ ok: true, path: '/x' })
    expect(ctx.forwardInvoke).toHaveBeenCalledWith('docs:save-image-bytes', [
      'image.gif',
      new Uint8Array([0x47, 0x49, 0x46, 0x38, 0x39, 0x61]),
    ])
  })

  it('does not save from a local file URL', async () => {
    const ctx = context()
    const answer = await createImageHandlers(document)['docs:save-image-as']!(ctx, [
      'file:///Users/me/secret.png',
    ])
    expect(answer).toEqual({ ok: false })
    expect(ctx.forwardInvoke).not.toHaveBeenCalled()
  })

  it('refuses to copy what is not a raster data URL', async () => {
    const copy = createImageHandlers(document)['docs:copy-image-to-clipboard']!
    expect(await copy(context(), ['data:text/html,<b>x</b>'])).toBe(false)
    expect(await copy(context(), ['data:image/svg+xml,<svg/>'])).toBe(false)
    expect(await copy(context(), [42])).toBe(false)
  })
})
