import { existsSync, readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'

/**
 * Runtime wasm assets live in node_modules during dev/tests but the packaged app
 * ships no node_modules (everything is bundled) — electron-builder copies them
 * into Resources/wasm instead (see apps/shell/electron-builder.cjs extraResources).
 */
const packagedPath = (fileName: string) => join(process.resourcesPath, 'wasm', fileName)

const req = () => createRequire(import.meta.url)

export function pdfiumWasmPath(): string {
  try {
    return req().resolve('@embedpdf/pdfium/pdfium.wasm')
  } catch {
    return packagedPath('pdfium.wasm')
  }
}

const GLOBAL_PDFIUM_KEY = '__genofficeSharedPdfiumPromise' as const
let sharedPdfiumPromise: Promise<unknown> | null = null

/**
 * Process-wide singleton loader for the @embedpdf/pdfium WASM instance.
 * Shared across apps/pdf (text-edit, image-edit, redaction, etc.) and
 * apps/shell (pdf2docx, pdf2pptx, pdf2xlsx, pdf2w) so only a single WASM
 * linear memory heap is allocated in the Electron main process.
 */
export function loadSharedPdfium<T = unknown>(): Promise<T> {
  const g = globalThis as Record<string, unknown>
  if (g[GLOBAL_PDFIUM_KEY]) {
    return g[GLOBAL_PDFIUM_KEY] as Promise<T>
  }
  sharedPdfiumPromise ??= (async () => {
    const { init } = (await import('@embedpdf/pdfium')) as unknown as {
      init(overrides: object): Promise<{ pdfium?: unknown } | unknown>
    }
    const raw = readFileSync(pdfiumWasmPath())
    // Exact slice: Buffer.buffer may be a shared pool larger than the file
    const wasmBinary = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength)
    // thisProgram: emscripten synthesizes an environ whose `_` entry defaults
    // to process.argv[1] and writes it through ASCII-asserting stringToAscii,
    // so a non-ASCII path in argv aborts the runtime at first use. A fixed
    // ASCII program name defuses the only variable entry.
    const wrapped = (await init({ wasmBinary, thisProgram: 'genoffice-pdf' })) as {
      pdfium?: unknown
    }
    const m = (wrapped.pdfium ?? wrapped) as { _PDFiumExt_Init(): void }
    m._PDFiumExt_Init()
    return m
  })().catch((err) => {
    sharedPdfiumPromise = null
    delete g[GLOBAL_PDFIUM_KEY]
    throw err
  })
  g[GLOBAL_PDFIUM_KEY] = sharedPdfiumPromise
  return sharedPdfiumPromise as Promise<T>
}

const GLOBAL_PDFIUM_CHAIN_KEY = '__genofficeSharedPdfiumChain' as const

/**
 * Process-wide FIFO mutex serializing every @embedpdf/pdfium WASM call across
 * apps/pdf and apps/shell (text-edit, image-edit, redaction, pdf2docx, pdf2pptx,
 * pdf2xlsx, pdf2w) so concurrent tabs/conversions never interleave on the shared heap.
 */
export function chainPdfium<T>(fn: () => Promise<T>): Promise<T> {
  const g = globalThis as Record<string, unknown>
  const prev = (g[GLOBAL_PDFIUM_CHAIN_KEY] as Promise<unknown> | undefined) ?? Promise.resolve()
  const run = prev.then(fn)
  g[GLOBAL_PDFIUM_CHAIN_KEY] = run.catch(() => undefined)
  return run
}

export function hbSubsetWasmPath(): string {
  const r = req()
  try {
    // harfbuzzjs ≤0.10 ships hb-subset.wasm at the package root with no exports map
    return r.resolve('harfbuzzjs/hb-subset.wasm')
  } catch {
    /* fall through */
  }
  try {
    // harfbuzzjs ≥1.x seals subpaths; the wasm sits next to the exported entry point
    const p = join(dirname(r.resolve('harfbuzzjs')), 'harfbuzz-subset.wasm')
    if (existsSync(p)) return p
  } catch {
    /* fall through */
  }
  return packagedPath('hb-subset.wasm')
}
