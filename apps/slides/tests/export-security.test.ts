import { trustedIpcEvent } from '../../../fixtures/trusted-ipc-event'
import { mkdtempSync, rmSync, existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

const mocks = vi.hoisted(() => ({
  handlers: new Map<string, (...args: never[]) => unknown>(),
  openDialog: vi.fn(),
  saveDialog: vi.fn(),
  hardenSpy: vi.fn(() => ({ updateTempDir: vi.fn(), dispose: vi.fn() })),
  windows: [] as Array<Record<string, unknown>>,
}))

vi.mock('electron', () => {
  class FakeBrowserWindow {
    readonly webContents = {
      id: 99,
      executeJavaScript: async (): Promise<void> => {},
      print: vi.fn((_opts: Record<string, unknown>, cb: (ok: boolean, reason: string) => void) =>
        cb(true, ''),
      ),
      printToPDF: vi.fn(async () => Buffer.from('%PDF-1.4 test')),
    }
    destroyed = false
    constructor(opts: Record<string, unknown>) {
      mocks.windows.push({ opts, instance: this })
    }
    async loadFile(): Promise<void> {}
    show(): void {}
    focus(): void {}
    isDestroyed(): boolean {
      return this.destroyed
    }
    destroy(): void {
      this.destroyed = true
    }
    static fromWebContents(): null {
      return null
    }
    static getFocusedWindow(): null {
      return null
    }
  }
  return {
    app: {
      getPath: () => tmpdir(),
      getName: () => 'slides-test',
      getVersion: () => '0',
      whenReady: () => Promise.resolve(),
    },
    dialog: {
      showOpenDialog: mocks.openDialog,
      showSaveDialog: mocks.saveDialog,
    },
    clipboard: { writeBuffer: () => {} },
    ipcMain: {
      handle: (channel: string, fn: (...args: never[]) => unknown) =>
        mocks.handlers.set(channel, fn),
      on: () => {},
      removeHandler: () => {},
    },
    BrowserWindow: FakeBrowserWindow,
    webContents: { getAllWebContents: () => [], fromId: () => null },
    Menu: { buildFromTemplate: () => ({}), setApplicationMenu: () => {} },
    session: {
      defaultSession: { protocol: { handle: () => {} }, setDisplayMediaRequestHandler: () => {} },
    },
    nativeImage: {},
    shell: { openPath: () => Promise.resolve(''), showItemInFolder: () => {} },
    desktopCapturer: { getSources: async () => [] },
    WebContentsView: class {},
  }
})

vi.mock('@dtoffice/electron-utils/hidden-print-guard', async (importOriginal) => {
  const actual =
    await importOriginal<typeof import('@dtoffice/electron-utils/hidden-print-guard')>()
  return {
    ...actual,
    hardenHiddenPrintWebContents: mocks.hardenSpy,
  }
})

vi.mock('../src/main/shaped-metrics', () => ({
  shapedMetricsReady: async () => {},
  refineComplexWidths: async () => {},
  complexScriptOf: () => null,
  initShapedMetrics: () => {},
  gtMeasure: (t: string) => ({ width: t.length * 8 }),
  shapedFamily: () => null,
  shapedMeasure: () => ({ width: 0 }),
}))

import { registerSlidesIpc } from '../src/main/slides-main'

const roots: string[] = []
afterEach(() => {
  for (const r of roots.splice(0)) rmSync(r, { recursive: true, force: true })
})

function tempDir(): string {
  const d = mkdtempSync(join(tmpdir(), 'slides-export-sec-'))
  roots.push(d)
  return d
}

const VALID_PNG_B64 = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]).toString(
  'base64',
)

describe('slides export & print security guards', () => {
  beforeAll(() => registerSlidesIpc())
  beforeEach(() => {
    mocks.openDialog.mockReset()
    mocks.saveDialog.mockReset()
    mocks.hardenSpy.mockClear()
    mocks.windows.length = 0
  })

  it('rejects slides:export-pdf when target path was not authorized by pick-export-pdf-path', async () => {
    const dir = tempDir()
    const target = join(dir, 'unauthorized.pdf')
    const exportPdf = mocks.handlers.get('slides:export-pdf')!
    const res = (await exportPdf(
      trustedIpcEvent({ id: 101 }, 'genoffice-app://slides/index.html') as never,
      { pages: [{ png: VALID_PNG_B64 }], widthPx: 1280, heightPx: 720, filePath: target } as never,
    )) as { ok: boolean; error?: string }
    expect(res.ok).toBe(false)
    expect(res.error).toMatch(/unauthorized/i)
    expect(existsSync(target)).toBe(false)
  })

  it('allows slides:export-pdf only for the sender that picked the path and hardens the hidden window', async () => {
    const dir = tempDir()
    const target = join(dir, 'deck.pdf')
    mocks.saveDialog.mockResolvedValue({ canceled: false, filePath: target })

    const pickPdf = mocks.handlers.get('slides:pick-export-pdf-path')!
    await expect(
      pickPdf(
        trustedIpcEvent({ id: 102 }, 'genoffice-app://slides/index.html') as never,
        'deck.pdf' as never,
      ),
    ).resolves.toBe(target)

    const exportPdf = mocks.handlers.get('slides:export-pdf')!
    // Different sender is still denied
    const denied = (await exportPdf(
      trustedIpcEvent({ id: 103 }, 'genoffice-app://slides/index.html') as never,
      { pages: [{ png: VALID_PNG_B64 }], widthPx: 1280, heightPx: 720, filePath: target } as never,
    )) as { ok: boolean }
    expect(denied.ok).toBe(false)

    // Authorized sender succeeds and wraps hidden window with hardenHiddenPrintWebContents
    const ok = (await exportPdf(
      trustedIpcEvent({ id: 102 }, 'genoffice-app://slides/index.html') as never,
      { pages: [{ png: VALID_PNG_B64 }], widthPx: 1280, heightPx: 720, filePath: target } as never,
    )) as { ok: boolean }
    expect(ok.ok).toBe(true)
    expect(mocks.hardenSpy).toHaveBeenCalledTimes(1)
    expect(existsSync(target)).toBe(true)
  })

  it('rejects slides:export-images to unauthorized directories or non-image payloads', async () => {
    const dir = tempDir()
    const exportImages = mocks.handlers.get('slides:export-images')!

    // Unauthorized dir
    const unauth = (await exportImages(
      trustedIpcEvent({ id: 104 }, 'genoffice-app://slides/index.html') as never,
      { dir, baseName: 'deck', format: 'png', pngsBase64: [VALID_PNG_B64] } as never,
    )) as { ok: boolean; error?: string }
    expect(unauth.ok).toBe(false)
    expect(unauth.error).toMatch(/unauthorized/i)

    // Authorize dir via picker, then reject invalid PNG magic bytes
    mocks.openDialog.mockResolvedValue({ canceled: false, filePaths: [dir] })
    const pickDir = mocks.handlers.get('slides:pick-export-dir')!
    await expect(
      pickDir(trustedIpcEvent({ id: 104 }, 'genoffice-app://slides/index.html') as never),
    ).resolves.toBe(dir)

    const badMagic = (await exportImages(
      trustedIpcEvent({ id: 104 }, 'genoffice-app://slides/index.html') as never,
      {
        dir,
        baseName: '../escape',
        format: 'png',
        pngsBase64: [Buffer.from('not-a-png').toString('base64')],
      } as never,
    )) as { ok: boolean; error?: string }
    expect(badMagic.ok).toBe(false)
    expect(badMagic.error).toMatch(/signature/i)

    // Valid PNG writes strictly inside dir with sanitized baseName
    const valid = (await exportImages(
      trustedIpcEvent({ id: 104 }, 'genoffice-app://slides/index.html') as never,
      { dir, baseName: '../../slide', format: 'png', pngsBase64: [VALID_PNG_B64] } as never,
    )) as { ok: boolean; paths?: string[] }
    expect(valid.ok).toBe(true)
    expect(valid.paths).toEqual([join(dir, 'slide-01.png')])
    expect(existsSync(join(dir, 'slide-01.png'))).toBe(true)
  })
})
