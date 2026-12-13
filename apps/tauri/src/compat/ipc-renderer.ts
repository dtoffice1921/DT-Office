/**
 * Electron `ipcRenderer` / `contextBridge` / `webUtils` on top of Tauri.
 *
 * The apps' preloads are bundled unchanged with `electron` aliased to
 * ./electron-shim.ts, so `ipcRenderer.invoke('markdown:save', req)` lands here
 * and becomes `invoke('ipc_invoke', { channel, args })` on the Rust side
 * (apps/tauri/src-tauri/src/ipc.rs). Main → renderer messages arrive as Tauri
 * events named `eipc/<channel>` whose payload is the listener argument list.
 *
 * A few channels are answered in JS (./js-handlers.ts) because the logic they
 * need is already pure TypeScript in the repo.
 */

import { perfSpan, perfStart } from './perf-trace'

/** What the shim needs from Tauri; injectable so tests run without a webview. */
export interface Transport {
  invoke(command: string, args: Record<string, unknown>): Promise<unknown>
  /** Subscribe to an event targeted at this window; resolves to an unsubscribe. */
  listen(event: string, handler: (payload: unknown) => void): Promise<() => void>
}

/** Minimal stand-in for Electron.IpcRendererEvent: preload listeners ignore it. */
export interface ShimEvent {
  sender: null
  senderId: 0
}

export type Listener = (event: ShimEvent, ...args: unknown[]) => void

/** A JS-side handler: return a value, or `undefined` to fall through to Rust. */
export type JsHandler = (
  context: HandlerContext,
  args: unknown[],
) => Promise<unknown> | unknown | typeof FALL_THROUGH

export interface HandlerContext {
  /** forward a channel (possibly with rewritten args) to the Rust side */
  forwardInvoke(channel: string, args: unknown[]): Promise<unknown>
  forwardSend(channel: string, args: unknown[]): void
  /** deliver a main → renderer message to this window's own listeners */
  emitLocal(channel: string, args: unknown[]): void
  /** path of the document this window holds, as last reported by Rust */
  docPath(): string | null
}

export const FALL_THROUGH = Symbol('fall-through')

/** Same mapping as `event_name` in ipc.rs; keep the two in step. */
export function eventName(channel: string): string {
  return `eipc/${channel.replace(/[^A-Za-z0-9\-/:_]/g, '_')}`
}

const SHIM_EVENT: ShimEvent = { sender: null, senderId: 0 }

/** Same tag as `bytes_arg` in docs.rs: Tauri's JSON IPC turns an ArrayBuffer into `{}`. */
export interface TaggedBytes {
  __dtoBytes: string
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = ''
  const CHUNK = 0x8000
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK))
  }
  return btoa(binary)
}

/** Binary arguments (ArrayBuffer, typed arrays) travel base64-tagged. */
export function encodeArg(value: unknown): unknown {
  if (value instanceof ArrayBuffer) {
    return { __dtoBytes: bytesToBase64(new Uint8Array(value)) } satisfies TaggedBytes
  }
  if (ArrayBuffer.isView(value)) {
    const view = new Uint8Array(value.buffer, value.byteOffset, value.byteLength)
    return { __dtoBytes: bytesToBase64(view) } satisfies TaggedBytes
  }
  return value
}

export function base64ToUint8(base64: string): Uint8Array {
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i)
  return bytes
}

function isTaggedBytes(value: object): value is TaggedBytes {
  const keys = Object.keys(value)
  return (
    keys.length === 1 &&
    keys[0] === '__dtoBytes' &&
    typeof (value as TaggedBytes).__dtoBytes === 'string'
  )
}

/**
 * Binary values coming back (the Node sidecar's Buffers, see
 * sidecar/host.ts) arrive base64-tagged too: turn them into Uint8Array, as
 * Electron's structured clone would have delivered them.
 */
export function decodeValue(value: unknown): unknown {
  if (value === null || typeof value !== 'object') return value
  if (Array.isArray(value)) {
    let out: unknown[] | null = null
    for (let i = 0; i < value.length; i++) {
      const item = decodeValue(value[i])
      if (item !== value[i]) (out ??= value.slice())[i] = item
    }
    return out ?? value
  }
  if (isTaggedBytes(value)) return base64ToUint8(value.__dtoBytes)
  let out: Record<string, unknown> | null = null
  for (const [key, item] of Object.entries(value)) {
    const decoded = decodeValue(item)
    if (decoded !== item) (out ??= { ...(value as Record<string, unknown>) })[key] = decoded
  }
  return out ?? value
}

/** Channels whose answer carries the path of the document the window now holds. */
const DOC_PATH_CHANNEL = /:(save|save-as|save-new|consume-pending-open|open|open-path)$/

export class IpcRendererShim {
  private readonly listeners = new Map<string, Set<Listener>>()
  private readonly subscriptions = new Map<string, Promise<() => void>>()
  private currentDocPath: string | null = null

  constructor(
    private readonly transport: Transport,
    private readonly handlers: Record<string, JsHandler> = {},
  ) {}

  private readonly context: HandlerContext = {
    forwardInvoke: (channel, args) => this.rustInvoke(channel, args),
    forwardSend: (channel, args) => this.rustSend(channel, args),
    emitLocal: (channel, args) => this.dispatch(channel, args),
    docPath: () => this.currentDocPath,
  }

  async invoke(channel: string, ...args: unknown[]): Promise<unknown> {
    const handler = this.handlers[channel]
    if (handler) {
      const answer = await handler(this.context, args)
      if (answer !== FALL_THROUGH) return answer
    }
    return this.rustInvoke(channel, args)
  }

  send(channel: string, ...args: unknown[]): void {
    const handler = this.handlers[channel]
    if (handler) {
      Promise.resolve(handler(this.context, args))
        .then((answer) => {
          if (answer === FALL_THROUGH) this.rustSend(channel, args)
        })
        .catch((error: unknown) => console.warn(`[tauri-compat] send ${channel}:`, error))
      return
    }
    this.rustSend(channel, args)
  }

  /**
   * Electron's synchronous send. A WKWebView has no synchronous IPC; the only
   * caller (the Word editor's context-menu claim) needs no answer.
   */
  sendSync(channel: string, ...args: unknown[]): undefined {
    this.send(channel, ...args)
    return undefined
  }

  on(channel: string, listener: Listener): this {
    let set = this.listeners.get(channel)
    if (!set) {
      set = new Set()
      this.listeners.set(channel, set)
    }
    set.add(listener)
    this.subscribe(channel)
    return this
  }

  once(channel: string, listener: Listener): this {
    const wrapped: Listener = (event, ...args) => {
      this.removeListener(channel, wrapped)
      listener(event, ...args)
    }
    return this.on(channel, wrapped)
  }

  removeListener(channel: string, listener: Listener): this {
    this.listeners.get(channel)?.delete(listener)
    return this
  }

  off(channel: string, listener: Listener): this {
    return this.removeListener(channel, listener)
  }

  removeAllListeners(channel?: string): this {
    if (channel) this.listeners.delete(channel)
    else this.listeners.clear()
    return this
  }

  /** Document path tracking for JS handlers that need the document folder. */
  get docPath(): string | null {
    return this.currentDocPath
  }

  private subscribe(channel: string): void {
    if (this.subscriptions.has(channel)) return
    const name = eventName(channel)
    this.subscriptions.set(
      channel,
      this.transport.listen(name, (payload) => {
        const args = decodeValue(Array.isArray(payload) ? payload : [payload]) as unknown[]
        this.dispatch(channel, args)
      }),
    )
  }

  private dispatch(channel: string, args: unknown[]): void {
    for (const listener of [...(this.listeners.get(channel) ?? [])]) {
      try {
        listener(SHIM_EVENT, ...args)
      } catch (error) {
        console.error(`[tauri-compat] listener for ${channel} threw:`, error)
      }
    }
  }

  private async rustInvoke(channel: string, args: unknown[]): Promise<unknown> {
    let result: unknown
    try {
      const t0 = perfStart()
      const encoded = args.map(encodeArg)
      const t1 = perfStart()
      const raw = await this.transport.invoke('ipc_invoke', { channel, args: encoded })
      const t2 = perfStart()
      result = decodeValue(raw)
      if (t0) {
        perfSpan(
          'ipc',
          t0,
          `channel=${channel} encode_ms=${Math.round(t1 - t0)} invoke_ms=${Math.round(t2 - t1)} decode_ms=${Math.round(performance.now() - t2)}`,
        )
      }
    } catch (error) {
      throw error instanceof Error ? error : new Error(String(error))
    }
    this.trackDocPath(channel, result)
    return result
  }

  private rustSend(channel: string, args: unknown[]): void {
    this.transport
      .invoke('ipc_send', { channel, args: args.map(encodeArg) })
      .catch((error: unknown) => console.warn(`[tauri-compat] send ${channel}:`, error))
  }

  private trackDocPath(channel: string, result: unknown): void {
    if (channel.endsWith(':consume-pending') && typeof result === 'string') {
      this.currentDocPath = result
    } else if (channel.endsWith(':open-decrypt') && result && typeof result === 'object') {
      // { ok, result: OpenDocxResult } once the password checked out
      this.trackDocPath(':open', (result as { result?: unknown }).result)
    } else if (DOC_PATH_CHANNEL.test(channel) && result && typeof result === 'object') {
      // a password prompt names the file but the window does not hold it yet
      if ((result as { needsPassword?: unknown }).needsPassword === true) return
      const path = (result as { path?: unknown }).path
      if (typeof path === 'string') this.currentDocPath = path
    }
  }
}

/** `contextBridge.exposeInMainWorld`: without context isolation it is a global. */
export const contextBridge = {
  exposeInMainWorld(key: string, api: unknown): void {
    ;(globalThis as Record<string, unknown>)[key] = api
  },
}

/** No OS path for a web File in a WKWebView; drop-to-open is not ported yet. */
export const webUtils = {
  getPathForFile(_file: File): string {
    return ''
  },
}

/**
 * `webFrame` spelling hooks (Sheets' F7 dialog). WKWebView does not expose the
 * system spell checker to page script, so every word reads as correct and no
 * suggestions come back: the dialog opens and reports nothing to fix.
 */
export const webFrame = {
  isWordMisspelled(_word: string): boolean {
    return false
  },
  getWordSuggestions(_word: string): string[] {
    return []
  },
}
