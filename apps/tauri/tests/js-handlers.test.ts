import { describe, expect, it, vi } from 'vitest'
import type { HandlerContext } from '../src/compat/ipc-renderer'
import { createJsHandlers, dirnameOf, withAssetBase } from '../src/compat/js-handlers'

function context(docPath: string | null) {
  return {
    forwardInvoke: vi.fn<HandlerContext['forwardInvoke']>(async () => ({ ok: true })),
    forwardSend: vi.fn<HandlerContext['forwardSend']>(),
    emitLocal: vi.fn<HandlerContext['emitLocal']>(),
    docPath: () => docPath,
  } satisfies HandlerContext
}

describe('dirnameOf', () => {
  it('handles posix paths and the root', () => {
    expect(dirnameOf('/Users/me/a.html')).toBe('/Users/me')
    expect(dirnameOf('/a.html')).toBe('/')
    expect(dirnameOf('a.html')).toBe('')
  })
})

describe('html preview and print documents', () => {
  it('adds the html-asset base of the document folder', () => {
    const html = withAssetBase('<html><head></head><body></body></html>', '/Users/me/site/a.html')
    expect(html).toContain('<base href="html-asset://local/Users/me/site/">')
  })

  it('leaves an untitled document without a base', () => {
    expect(withAssetBase('<p>x</p>', null)).toBe('<p>x</p>')
  })

  it('rewrites the export request before it reaches Rust', async () => {
    const handlers = createJsHandlers(undefined)
    const ctx = context('/d/a.html')
    await handlers['html:export-pdf'](ctx, [{ html: '<head></head>', suggestedName: 'a' }])
    expect(ctx.forwardInvoke).toHaveBeenCalledWith('html:export-pdf', [
      { html: '<head><base href="html-asset://local/d/"></head>', suggestedName: 'a' },
    ])
  })

  it('pushes the preview with its base', () => {
    const ctx = context('/d/a.html')
    createJsHandlers(undefined)['html:preview-update'](ctx, ['<head></head>'])
    expect(ctx.forwardSend).toHaveBeenCalledWith('html:preview-update', [
      '<head><base href="html-asset://local/d/"></head>',
    ])
  })
})

describe('AI panel preferences', () => {
  it('shows the AI sidebar by default and persists changes locally', () => {
    const store = new Map<string, string>()
    const storage = {
      getItem: (k: string) => store.get(k) ?? null,
      setItem: (k: string, v: string) => void store.set(k, v),
    } as Storage
    const handlers = createJsHandlers(storage)
    const ctx = context(null)
    expect(handlers['app:get-ai-panel-prefs'](ctx, [])).toMatchObject({ showAiSidebar: true })
    const next = handlers['app:set-ai-panel-prefs'](ctx, [{ side: 'left' }])
    expect(next).toMatchObject({ side: 'left', showAiSidebar: true })
    expect(ctx.emitLocal).toHaveBeenCalledWith('app:ai-panel-prefs-changed', [next])
    expect(handlers['app:get-ai-panel-prefs'](ctx, [])).toMatchObject({ side: 'left' })
  })

  it('ignores preferences saved while the panel was hidden by default', () => {
    const storage = {
      getItem: (k: string) =>
        k === 'dto-tauri:ai-panel-prefs' ? JSON.stringify({ showAiSidebar: false }) : null,
      setItem: () => undefined,
    } as unknown as Storage
    const handlers = createJsHandlers(storage)
    expect(handlers['app:get-ai-panel-prefs'](context(null), [])).toMatchObject({
      showAiSidebar: true,
    })
  })
})
