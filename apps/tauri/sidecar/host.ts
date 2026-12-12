// The Node sidecar's line to the Tauri shell: newline-delimited JSON on
// stdin/stdout. The Rust side (src-tauri/src/sidecar.rs) starts this process
// the first time a Sheets, Slides or PDF window opens.
//
// Rust -> sidecar
//   { t: 'init', paths, version, locale }            once, first line
//   { t: 'open', win, kind, path }                   a document window opened
//   { t: 'close', win }                              that window is gone
//   { t: 'focus', win }                              that window has focus
//   { t: 'invoke', id, win, channel, args }          ipcRenderer.invoke
//   { t: 'send', win, channel, args }                ipcRenderer.send
//   { t: 'menu', win, command }                      File menu: save, save-as, print
//   { t: 'close-request', id, win }                  may it close? (unsaved changes)
//   { t: 'reply', id, ok, value | error }            answer to a 'call' below
// sidecar -> Rust
//   { t: 'ready', channels }                         after init; handled channels
//   { t: 'channels', channels }                      more channels registered
//   { t: 'result', id, ok, value | error }           answer to an 'invoke' or 'close-request'
//   { t: 'emit', win, channel, args }                webContents.send
//   { t: 'call', id, method, params }                dialogs, shell, window ops
//
// Binary values travel as { __dtoBytes: base64 }, the same tag the renderer
// shim (src/compat/ipc-renderer.ts) uses.
import { createInterface } from 'node:readline'

export interface TaggedBytes {
  __dtoBytes: string
}

function isTagged(value: unknown): value is TaggedBytes {
  return (
    !!value &&
    typeof value === 'object' &&
    typeof (value as TaggedBytes).__dtoBytes === 'string' &&
    Object.keys(value).length === 1
  )
}

/** Tagged base64 -> Buffer, recursively (handlers expect Uint8Array/Buffer). */
export function decodeValue(value: unknown): unknown {
  if (isTagged(value)) return Buffer.from(value.__dtoBytes, 'base64')
  if (Array.isArray(value)) return value.map(decodeValue)
  if (value && typeof value === 'object' && Object.getPrototypeOf(value) === Object.prototype) {
    const out: Record<string, unknown> = {}
    for (const [key, item] of Object.entries(value)) out[key] = decodeValue(item)
    return out
  }
  return value
}

/** Buffers, typed arrays, Maps and Sets -> JSON-safe values, recursively. */
export function encodeValue(value: unknown, seen = new WeakSet<object>()): unknown {
  if (value === undefined) return null
  if (value === null || typeof value !== 'object') {
    if (typeof value === 'bigint') return Number(value)
    if (typeof value === 'function' || typeof value === 'symbol') return null
    return value
  }
  if (value instanceof ArrayBuffer) return { __dtoBytes: Buffer.from(value).toString('base64') }
  if (ArrayBuffer.isView(value)) {
    return {
      __dtoBytes: Buffer.from(value.buffer, value.byteOffset, value.byteLength).toString('base64'),
    }
  }
  if (value instanceof Date) return value.toISOString()
  if (value instanceof Error) return { message: value.message, name: value.name }
  if (seen.has(value)) return null
  seen.add(value)
  try {
    if (Array.isArray(value)) return value.map((item) => encodeValue(item, seen))
    if (value instanceof Map) {
      return Object.fromEntries([...value].map(([k, v]) => [String(k), encodeValue(v, seen)]))
    }
    if (value instanceof Set) return [...value].map((item) => encodeValue(item, seen))
    const out: Record<string, unknown> = {}
    for (const [key, item] of Object.entries(value)) {
      if (item === undefined || typeof item === 'function') continue
      out[key] = encodeValue(item, seen)
    }
    return out
  } finally {
    seen.delete(value)
  }
}

type Message = Record<string, unknown> & { t: string }
type Listener = (message: Message) => void

const pendingCalls = new Map<
  number,
  { resolve: (v: unknown) => void; reject: (e: Error) => void }
>()
let nextCallId = 1
let listener: Listener = () => {}

/** stdout carries the protocol only; route stray console.log output to stderr. */
const writeOut = process.stdout.write.bind(process.stdout)
console.log = (...args: unknown[]) => console.error(...args)
console.info = (...args: unknown[]) => console.error(...args)

export function post(message: Message): void {
  writeOut(`${JSON.stringify(message)}\n`)
}

/** Ask the Rust shell to do something only it can (a dialog, a window op). */
export function call<T = unknown>(
  method: string,
  params: Record<string, unknown> = {},
): Promise<T> {
  const id = nextCallId++
  return new Promise<T>((resolve, reject) => {
    pendingCalls.set(id, { resolve: resolve as (v: unknown) => void, reject })
    post({ t: 'call', id, method, params: encodeValue(params) as Record<string, unknown> })
  })
}

export function onMessage(fn: Listener): void {
  listener = fn
}

export function startReading(): void {
  const rl = createInterface({ input: process.stdin, crlfDelay: Infinity })
  rl.on('line', (line) => {
    if (!line.trim()) return
    let message: Message
    try {
      message = JSON.parse(line) as Message
    } catch {
      console.error('[sidecar] bad line from shell')
      return
    }
    if (message.t === 'reply') {
      const waiter = pendingCalls.get(message.id as number)
      pendingCalls.delete(message.id as number)
      if (!waiter) return
      if (message.ok) waiter.resolve(decodeValue(message.value))
      else waiter.reject(new Error(String(message.error ?? 'shell call failed')))
      return
    }
    listener(message)
  })
  // the shell closed our stdin: it quit, so do we
  rl.on('close', () => process.exit(0))
}
