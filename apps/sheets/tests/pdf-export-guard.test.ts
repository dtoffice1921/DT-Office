import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const mocks = vi.hoisted(() => ({
  saveDialog: vi.fn(),
  hardenSpy: vi.fn(() => ({ updateTempDir: vi.fn(), dispose: vi.fn() })),
  loadedHtmls: [] as string[],
  windowOpts: [] as Array<Record<string, unknown>>,
}))

vi.mock('electron', () => {
  class FakeBrowserWindow {
    readonly webContents = {
      id: 77,
      printToPDF: vi.fn(async () => Buffer.from('%PDF-1.4 sheets')),
      print: vi.fn((_opts: Record<string, unknown>, cb: (ok: boolean, reason: string) => void) =>
        cb(true, ''),
      ),
    }
    destroyed = false
    constructor(opts: Record<string, unknown>) {
      mocks.windowOpts.push(opts)
    }
    async loadFile(path: string): Promise<void> {
      mocks.loadedHtmls.push(readFileSync(path, 'utf8'))
    }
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
  }
  return {
    BrowserWindow: FakeBrowserWindow,
    dialog: {
      showSaveDialog: mocks.saveDialog,
    },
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

vi.mock('@dtoffice/electron-utils', async (importOriginal) => {
  const actual = await importOriginal<typeof import('@dtoffice/electron-utils')>()
  return {
    ...actual,
    isHeadlessMode: () => false,
    showSaveDialogWithMemory: mocks.saveDialog,
  }
})

import { exportPdf, printWorkbook } from '../src/main/pdf-export'

const roots: string[] = []
afterEach(() => {
  for (const r of roots.splice(0)) rmSync(r, { recursive: true, force: true })
})

describe('sheets pdf-export hidden print window hardening', () => {
  beforeEach(() => {
    mocks.saveDialog.mockReset()
    mocks.hardenSpy.mockClear()
    mocks.loadedHtmls.length = 0
    mocks.windowOpts.length = 0
  })

  it('injects strict script-none CSP and hardens BrowserWindow on exportPdf', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-pdf-guard-'))
    roots.push(dir)
    const outPdf = join(dir, 'book.pdf')
    mocks.saveDialog.mockResolvedValue({ canceled: false, filePath: outPdf })

    const res = await exportPdf(
      { sender: { id: 1 } } as never,
      {
        html: '<!doctype html><html><head></head><body><script>alert(1)</script></body></html>',
        fileName: 'book.pdf',
        pageSize: 'A4',
        landscape: false,
        margins: { top: 0.5, right: 0.5, bottom: 0.5, left: 0.5 },
        scale: 1,
      } as never,
    )

    expect(res).toEqual({ canceled: false, path: outPdf })
    expect(mocks.hardenSpy).toHaveBeenCalledTimes(1)
    expect(mocks.loadedHtmls[0]).toContain("script-src 'none'")
    expect(mocks.windowOpts[0]).toMatchObject({
      show: false,
      webPreferences: {
        sandbox: true,
        contextIsolation: true,
        nodeIntegration: false,
        javascript: false,
      },
    })
  })

  it('injects strict script-none CSP and hardens BrowserWindow on printWorkbook', async () => {
    const res = await printWorkbook(
      { sender: { id: 1 } } as never,
      {
        html: '<!doctype html><html><head></head><body><table></table></body></html>',
        fileName: 'book.xlsx',
        pageSize: 'A4',
        landscape: false,
        margins: { top: 0.5, right: 0.5, bottom: 0.5, left: 0.5 },
        scale: 1,
        deviceName: '',
      } as never,
    )

    expect(res.ok).toBe(true)
    expect(mocks.hardenSpy).toHaveBeenCalledTimes(1)
    expect(mocks.loadedHtmls[0]).toContain("script-src 'none'")
    expect(mocks.windowOpts[0]).toMatchObject({
      webPreferences: {
        sandbox: true,
        contextIsolation: true,
        nodeIntegration: false,
        javascript: false,
      },
    })
  })
})
