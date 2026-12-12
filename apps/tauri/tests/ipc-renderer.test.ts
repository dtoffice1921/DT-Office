import { describe, expect, it, vi } from 'vitest'
import {
  eventName,
  FALL_THROUGH,
  IpcRendererShim,
  type Transport,
} from '../src/compat/ipc-renderer'

function fakeTransport(answers: Record<string, unknown> = {}) {
  const handlers = new Map<string, (payload: unknown) => void>()
  const calls: Array<{ command: string; args: Record<string, unknown> }> = []
  const transport: Transport = {
    invoke: vi.fn(async (command: string, args: Record<string, unknown>) => {
      calls.push({ command, args })
      const channel = String(args.channel)
      if (channel in answers) {
        const answer = answers[channel]
        if (answer instanceof Error) throw answer.message
        return answer
      }
      return null
    }),
    listen: vi.fn(async (event: string, handler: (payload: unknown) => void) => {
      handlers.set(event, handler)
      return () => handlers.delete(event)
    }),
  }
  return {
    transport,
    calls,
    fire: (event: string, payload: unknown) => handlers.get(event)?.(payload),
  }
}

describe('eventName', () => {
  it('keeps channel names Tauri accepts and prefixes them', () => {
    expect(eventName('markdown:save-request')).toBe('eipc/markdown:save-request')
    expect(eventName('weird.name with space')).toBe('eipc/weird_name_with_space')
  })
})

describe('IpcRendererShim', () => {
  it('forwards invoke as ipc_invoke with the channel and argument list', async () => {
    const { transport, calls } = fakeTransport({ 'markdown:read-file': '# hi' })
    const ipc = new IpcRendererShim(transport)
    await expect(ipc.invoke('markdown:read-file', '/a.md')).resolves.toBe('# hi')
    expect(calls).toEqual([
      { command: 'ipc_invoke', args: { channel: 'markdown:read-file', args: ['/a.md'] } },
    ])
  })

  it('turns a Rust error string into a rejected Error', async () => {
    const { transport } = fakeTransport({ 'ai:stream': new Error('not ported') })
    const ipc = new IpcRendererShim(transport)
    await expect(ipc.invoke('ai:stream', {})).rejects.toThrow('not ported')
  })

  it('sends fire-and-forget channels as ipc_send', async () => {
    const { transport, calls } = fakeTransport()
    new IpcRendererShim(transport).send('markdown:dirty-changed', true)
    await Promise.resolve()
    expect(calls[0]).toEqual({
      command: 'ipc_send',
      args: { channel: 'markdown:dirty-changed', args: [true] },
    })
  })

  it('delivers events to listeners with the payload spread as arguments', async () => {
    const { transport, fire } = fakeTransport()
    const ipc = new IpcRendererShim(transport)
    const seen: unknown[][] = []
    const listener = (_e: unknown, ...args: unknown[]) => seen.push(args)
    ipc.on('markdown:save-request', listener)
    await Promise.resolve()
    fire('eipc/markdown:save-request', ['saveAs'])
    ipc.removeListener('markdown:save-request', listener)
    fire('eipc/markdown:save-request', ['save'])
    expect(seen).toEqual([['saveAs']])
    expect(transport.listen).toHaveBeenCalledTimes(1)
  })

  it('lets a JS handler answer or fall through to Rust', async () => {
    const { transport, calls } = fakeTransport({ 'x:b': 'from rust' })
    const ipc = new IpcRendererShim(transport, {
      'x:a': () => 'from js',
      'x:b': () => FALL_THROUGH,
    })
    await expect(ipc.invoke('x:a')).resolves.toBe('from js')
    await expect(ipc.invoke('x:b')).resolves.toBe('from rust')
    expect(calls.map((c) => c.args.channel)).toEqual(['x:b'])
  })

  it('tracks the document path from consume-pending and save results', async () => {
    const { transport } = fakeTransport({
      'html:consume-pending': '/docs/a.html',
      'html:save': { ok: true, path: '/docs/b.html' },
    })
    const ipc = new IpcRendererShim(transport)
    await ipc.invoke('html:consume-pending')
    expect(ipc.docPath).toBe('/docs/a.html')
    await ipc.invoke('html:save', { text: '' })
    expect(ipc.docPath).toBe('/docs/b.html')
  })
})
