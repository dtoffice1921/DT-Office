/**
 * Opt-in timing trace for UI stalls (Rust side: src-tauri/src/perf.rs).
 *
 * Off unless the app was started with DTO_PERF set; then every probe appends
 * one line to the perf log. Lines hold only timings, sizes and channel names:
 * never document content, file paths or base64 data. With tracing off, each
 * hook below is a single boolean check.
 */
import { invoke } from '@tauri-apps/api/core'

const STALL_MS = 100
const LATENCY_MS = 50

let on = false
let origin = 0

function now(): number {
  return Math.round(performance.now() - origin)
}

function emit(line: string): void {
  invoke('perf_log', { line }).catch(() => {})
}

export function perfEnabled(): boolean {
  return on
}

/** Milliseconds clock for callers measuring a span; 0 when tracing is off. */
export function perfStart(): number {
  return on ? performance.now() : 0
}

/** Log `kind key=value ...` with the elapsed time since `start`. */
export function perfSpan(kind: string, start: number, detail = ''): void {
  if (!on) return
  emit(
    `t=${now()} ${kind} ms=${Math.round(performance.now() - start)}${detail ? ` ${detail}` : ''}`,
  )
}

function watchFrames(): void {
  let last = performance.now()
  const tick = (time: number): void => {
    const gap = time - last
    if (gap > STALL_MS) emit(`t=${now()} stall frame_gap_ms=${Math.round(gap)}`)
    last = time
    requestAnimationFrame(tick)
  }
  requestAnimationFrame(tick)
}

function watchKeys(): void {
  window.addEventListener(
    'keydown',
    (event) => {
      const start = performance.now()
      const save = (event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 's'
      if (save) emit(`t=${now()} key cmd_s`)
      // time until the next painted frame after the key: typing latency
      requestAnimationFrame(() =>
        requestAnimationFrame(() => {
          const ms = Math.round(performance.now() - start)
          if (save || ms > LATENCY_MS) emit(`t=${now()} key_to_paint ms=${ms} save=${save}`)
        }),
      )
    },
    true,
  )
}

/** Time the byte hand-off fetch (genoffice-docx-media://handoff/...), without its URL. */
function watchHandoffFetch(): void {
  const original = window.fetch.bind(window)
  window.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url
    if (!url.includes('docx-media')) return original(input, init)
    const start = performance.now()
    const response = await original(input, init)
    const headers = Math.round(performance.now() - start)
    const body = await response.clone().arrayBuffer()
    emit(
      `t=${now()} handoff_fetch headers_ms=${headers} total_ms=${Math.round(performance.now() - start)} bytes=${body.byteLength}`,
    )
    return response
  }
}

async function init(): Promise<void> {
  if (typeof window === 'undefined' || !('__TAURI_INTERNALS__' in window)) return
  try {
    on = (await invoke<boolean>('perf_log', { line: '' })) === true
  } catch {
    return
  }
  if (!on) return
  origin = 0
  emit(`t=${now()} start page=${location.pathname.split('/').pop() ?? ''}`)
  watchFrames()
  watchKeys()
  watchHandoffFetch()
}

void init()
