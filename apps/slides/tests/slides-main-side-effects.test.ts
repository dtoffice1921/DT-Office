import { tmpdir } from 'node:os'
import { afterEach, describe, expect, it, vi } from 'vitest'

const ipcOn = vi.fn()
const ipcHandle = vi.fn()
const ipcRemoveHandler = vi.fn()
const ipcRemoveAllListeners = vi.fn()
const appListeners = new Map<string, Array<() => void>>()

vi.mock('electron', () => ({
  app: {
    isPackaged: false,
    getPath: () => tmpdir(),
    getName: () => 'slides-test',
    getVersion: () => '0.1.0',
    getLocale: () => 'en-US',
    whenReady: () => new Promise(() => {}),
    on: (event: string, listener: () => void) => {
      const list = appListeners.get(event) ?? []
      list.push(listener)
      appListeners.set(event, list)
    },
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
  appListeners.clear()
  ipcOn.mockClear()
  ipcHandle.mockClear()
  vi.restoreAllMocks()
  vi.resetModules()
})

describe('slides-main module-import hygiene (Phase 3)', () => {
  it('does not start autosave intervals or register IPC at import time, and unrefs the interval on registerSlidesIpc', async () => {
    const unrefSpy = vi.fn()
    const timerHandle = { unref: unrefSpy } as unknown as ReturnType<typeof setInterval>
    const setIntervalSpy = vi
      .spyOn(globalThis, 'setInterval')
      .mockReturnValue(timerHandle)
    const clearIntervalSpy = vi.spyOn(globalThis, 'clearInterval').mockImplementation(() => {})

    const mod = await import('../src/main/slides-main')

    // Zero top-level timers or IPC registrations on import
    expect(setIntervalSpy).not.toHaveBeenCalled()
    expect(ipcOn).not.toHaveBeenCalled()
    expect(ipcHandle).not.toHaveBeenCalled()

    mod.registerSlidesIpc()
    const onCountAfterFirst = ipcOn.mock.calls.length
    const handleCountAfterFirst = ipcHandle.mock.calls.length
    expect(onCountAfterFirst).toBeGreaterThanOrEqual(2)
    // Calling registerSlidesIpc() repeatedly is idempotent: one timer, one quit hook, no duplicate IPC
    mod.registerSlidesIpc()

    expect(setIntervalSpy).toHaveBeenCalledTimes(1)
    expect(unrefSpy).toHaveBeenCalledTimes(1)
    expect(ipcOn).toHaveBeenCalledWith('slides:autosave-pref', expect.any(Function))
    expect(ipcOn).toHaveBeenCalledWith('slides:close-save-result', expect.any(Function))
    expect(ipcOn).toHaveBeenCalledTimes(onCountAfterFirst)
    expect(ipcHandle).toHaveBeenCalledTimes(handleCountAfterFirst)

    const willQuitHooks = appListeners.get('will-quit') ?? []
    expect(willQuitHooks).toHaveLength(1)
    willQuitHooks[0]!()
    expect(clearIntervalSpy).toHaveBeenCalledWith(timerHandle)
  })
})
