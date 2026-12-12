import { describe, expect, it, vi } from 'vitest'
import {
  base64ToUint8,
  bytesToBase64,
  encodeArg,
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

describe('binary arguments and the Word editor channels', () => {
  it('tags ArrayBuffers and typed arrays as base64', () => {
    expect(encodeArg(new Uint8Array([104, 105]).buffer)).toEqual({ __dtoBytes: 'aGk=' })
    const view = new Uint8Array([0, 104, 105, 0]).subarray(1, 3)
    expect(encodeArg(view)).toEqual({ __dtoBytes: 'aGk=' })
    expect(encodeArg('text')).toBe('text')
  })

  it('sends binary invoke arguments tagged', async () => {
    const { transport, calls } = fakeTransport()
    await new IpcRendererShim(transport).invoke(
      'docs:write-merged-pdf',
      'a.pdf',
      new Uint8Array([104, 105]),
    )
    expect(calls[0].args).toEqual({
      channel: 'docs:write-merged-pdf',
      args: ['a.pdf', { __dtoBytes: 'aGk=' }],
    })
  })

  it('sendSync sends and answers undefined', async () => {
    const { transport, calls } = fakeTransport()
    expect(new IpcRendererShim(transport).sendSync('docs:context-menu-claim', 1)).toBeUndefined()
    await Promise.resolve()
    expect(calls).toEqual([
      { command: 'ipc_send', args: { channel: 'docs:context-menu-claim', args: [1] } },
    ])
  })

  it('tracks the document path from the Word open and save answers', async () => {
    const { transport } = fakeTransport({
      'docs:consume-pending-open': { path: '/Users/me/a.docx', base64: '' },
      'docs:save-as': { ok: true, path: '/Users/me/b.docx' },
    })
    const ipc = new IpcRendererShim(transport)
    await ipc.invoke('docs:consume-pending-open')
    expect(ipc.docPath).toBe('/Users/me/a.docx')
    await ipc.invoke('docs:save-as')
    expect(ipc.docPath).toBe('/Users/me/b.docx')
  })
})

describe('binary values coming back', () => {
  it('turns tagged base64 into Uint8Array in results and events', async () => {
    const tagged = { __dtoBytes: btoa('\x01\x02\x03') }
    const { transport, fire } = fakeTransport({
      'pdf:read-file': { bytes: tagged, name: 'a.pdf' },
    })
    const shim = new IpcRendererShim(transport)
    const result = (await shim.invoke('pdf:read-file', '/a.pdf')) as {
      bytes: Uint8Array
      name: string
    }
    expect(result.name).toBe('a.pdf')
    expect(result.bytes).toBeInstanceOf(Uint8Array)
    expect([...result.bytes]).toEqual([1, 2, 3])

    const got: unknown[] = []
    shim.on('pdf:chunk', (_e, ...args) => got.push(...args))
    await Promise.resolve()
    fire('eipc/pdf:chunk', [tagged, 'tail'])
    expect(got[0]).toBeInstanceOf(Uint8Array)
    expect(got[1]).toBe('tail')
  })

  it('leaves ordinary objects alone', async () => {
    const answer = { a: [1, { b: 'x' }], __dtoBytes: 'not alone' }
    const { transport } = fakeTransport({ 'x:y': answer })
    const shim = new IpcRendererShim(transport)
    expect(await shim.invoke('x:y')).toBe(answer)
  })
})

describe('binary IPC for large documents', () => {
  it('round-trips only the selected view across chunk boundaries', () => {
    const data = Uint8Array.from({ length: 65541 }, (_, i) => i % 256)
    for (const size of [0, 1, 2, 3, 32767, 32768, 32769, 65537]) {
      const view = data.subarray(2, 2 + size)
      const encoded = bytesToBase64(view)
      expect(encoded).toBe(Buffer.from(view).toString('base64'))
      expect(Buffer.from(base64ToUint8(encoded)).equals(Buffer.from(view))).toBe(true)
    }
  })

  it('uses the native encoder when available', () => {
    const bytes = Object.assign(new Uint8Array([1, 2, 3]), { toBase64: vi.fn(() => 'AQID') })
    expect(bytesToBase64(bytes)).toBe('AQID')
    expect(bytes.toBase64).toHaveBeenCalledOnce()
  })
})
