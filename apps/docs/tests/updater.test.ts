import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

/**
 * Main-process auto-updater flow (src/main/updater.ts): silent background
 * download over the generic CDN feed, one native dialog once the update is
 * downloaded, install-on-restart or defer until quit.
 */

const appState = { isPackaged: true }
const showMessageBox = vi.fn()

vi.mock('electron', () => ({
  app: {
    get isPackaged() {
      return appState.isPackaged
    },
    getVersion: () => '0.1.0',
  },
  dialog: {
    showMessageBox: (...args: unknown[]) => showMessageBox(...args),
  },
}))

type Listener = (...args: unknown[]) => unknown

const updaterState = {
  listeners: new Map<string, Listener>(),
  autoDownload: true,
  autoInstallOnAppQuit: false,
  disableDifferentialDownload: false,
}
const checkForUpdates = vi.fn(() => Promise.resolve(null))
const quitAndInstall = vi.fn()

vi.mock('electron-updater', () => ({
  autoUpdater: {
    on: (event: string, listener: Listener) => {
      updaterState.listeners.set(event, listener)
    },
    checkForUpdates: () => checkForUpdates(),
    quitAndInstall: (...args: unknown[]) => quitAndInstall(...(args as [boolean, boolean])),
    set autoDownload(v: boolean) {
      updaterState.autoDownload = v
    },
    set autoInstallOnAppQuit(v: boolean) {
      updaterState.autoInstallOnAppQuit = v
    },
    set disableDifferentialDownload(v: boolean) {
      updaterState.disableDifferentialDownload = v
    },
  },
}))

const FIRST_CHECK_DELAY_MS = 15_000

let platformSpy: { restore: () => void } | null = null

function setPlatform(platform: string): void {
  const original = Object.getOwnPropertyDescriptor(process, 'platform')!
  Object.defineProperty(process, 'platform', { value: platform })
  platformSpy = {
    restore: () => Object.defineProperty(process, 'platform', original),
  }
}

async function loadUpdater() {
  const mod = await import('../src/main/updater')
  return mod
}

beforeEach(() => {
  vi.resetModules()
  vi.useFakeTimers()
  appState.isPackaged = true
  updaterState.listeners.clear()
  updaterState.autoDownload = true
  updaterState.autoInstallOnAppQuit = false
  updaterState.disableDifferentialDownload = false
  showMessageBox.mockReset()
  checkForUpdates.mockClear()
  quitAndInstall.mockClear()
  setPlatform('darwin')
})

afterEach(() => {
  vi.useRealTimers()
  platformSpy?.restore()
  platformSpy = null
})

describe('initDocsAutoUpdater', () => {
  it('stays fail-closed disabled in unpacked (dev) runs', async () => {
    appState.isPackaged = false
    const { initDocsAutoUpdater } = await loadUpdater()
    initDocsAutoUpdater(() => null)
    vi.advanceTimersByTime(FIRST_CHECK_DELAY_MS)
    expect(updaterState.autoDownload).toBe(false)
    expect(updaterState.autoInstallOnAppQuit).toBe(false)
    expect(updaterState.listeners.size).toBe(0)
    expect(checkForUpdates).not.toHaveBeenCalled()
    expect(quitAndInstall).not.toHaveBeenCalled()
  })

  it('stays fail-closed disabled in packaged standalone runs without Ed25519 signing', async () => {
    const { initDocsAutoUpdater } = await loadUpdater()
    initDocsAutoUpdater(() => null)
    vi.advanceTimersByTime(FIRST_CHECK_DELAY_MS * 10)
    expect(updaterState.autoDownload).toBe(false)
    expect(updaterState.autoInstallOnAppQuit).toBe(false)
    expect(updaterState.listeners.size).toBe(0)
    expect(checkForUpdates).not.toHaveBeenCalled()
    expect(quitAndInstall).not.toHaveBeenCalled()
  })
})
