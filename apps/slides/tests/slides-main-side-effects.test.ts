import { tmpdir } from 'node:os'
import { afterEach, describe, expect, it, vi } from 'vitest'

const ipcOn = vi.fn()
const ipcHandle = vi.fn()
const ipcRemoveHandler = vi.fn()
const ipcRemoveAllListeners = vi.fn()

vi.mock('electron', () => ({
  app: {
    isPackaged: false,
    getPath: () => tmpdir(),
    getName: () => 'slides-test',
    getVersion: () => '0.1.0',
    getLocale: () => 'en-US',
    whenReady: () => new Promise(() => {}),
  },
  BrowserWindow: {
    getAllWindows: () => [],
    fromWebContents: () => null,
    getFocusedWindow: () => null,
  },
  Menu: { buildFromTemplate: () => ({}), setApplicationMenu: () => {} },
  WebContentsView: class {},
  clipboard: {},
  desktopCapturer: {},
  dialog: {},
  ipcMain: {
    on: ipcOn,
    handle: ipcHandle,
    removeHandler: ipcRemoveHandler,
    removeAllListeners: ipcRemoveAllListeners,
  },
  nativeImage: {},
  session: {
    defaultSession: { protocol: { handle: () => {} }, setDisplayMediaRequestHandler: () => {} },
  },
  shell: {},
  systemPreferences: {},
  webContents: { getAllWebContents: () => [], fromId: () => null },
}))

vi.mock('../src/main/shaped-metrics', () => ({
  shapedMetricsReady: async () => {},
  refineComplexWidths: async () => {},
  complexScriptOf: () => null,
  initShapedMetrics: () => {},
  gtMeasure: (t: string) => ({ width: t.length * 8 }),
  shapedFamily: () => null,
  shapedMeasure: () => ({ width: 0 }),
}))

afterEach(() => {
  vi.restoreAllMocks()
  vi.resetModules()
})

describe('slides-main module-import hygiene (Phase 3)', () => {
  it('does not start autosave intervals or register IPC at import time, and unrefs the interval on registerSlidesIpc', async () => {
    const unrefSpy = vi.fn()
    const setIntervalSpy = vi
      .spyOn(globalThis, 'setInterval')
      .mockReturnValue({ unref: unrefSpy } as unknown as ReturnType<typeof setInterval>)

    const mod = await import('../src/main/slides-main')

    // Zero top-level timers or IPC registrations on import
    expect(setIntervalSpy).not.toHaveBeenCalled()
    expect(ipcOn).not.toHaveBeenCalled()
    expect(ipcHandle).not.toHaveBeenCalled()

    mod.registerSlidesIpc()

    expect(setIntervalSpy).toHaveBeenCalledTimes(1)
    expect(unrefSpy).toHaveBeenCalledTimes(1)
    expect(ipcOn).toHaveBeenCalledWith('slides:autosave-pref', expect.any(Function))
    expect(ipcOn).toHaveBeenCalledWith('slides:close-save-result', expect.any(Function))
  })
})
