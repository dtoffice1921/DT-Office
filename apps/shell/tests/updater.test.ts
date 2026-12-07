import { createHash, generateKeyPairSync, sign } from 'node:crypto'
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { UpdateUiState } from '../src/shared/update-api'

/**
 * Main-process auto-updater flow (src/main/updater.ts):
 * - Calls checkForUpdatesAndNotify() on startup and periodically when auto-check is enabled.
 * - Pushes checking / available / downloading (progress) / downloaded / up-to-date / error
 *   states to the React renderer via syncUpdateState / pushUpdateState.
 * - Supports manual checks from Settings (fromSettings: true) and Help menu dialogs.
 */

const appState = {
  isPackaged: true,
  exePath: '/Applications/DTOffice.app/Contents/MacOS/DTOffice',
}

const openExternal = vi.hoisted(() => vi.fn())
const appQuit = vi.hoisted(() => vi.fn())
const showMessageBox = vi.hoisted(() =>
  vi.fn<(opts: unknown) => Promise<{ response: number }>>(() => Promise.resolve({ response: 0 })),
)
const readFileSyncMock = vi.hoisted(() => vi.fn<(...args: unknown[]) => string>())
const prepareMacZipMock = vi.hoisted(() =>
  vi.fn<() => Promise<{ ok: boolean; reason?: string; error?: string }>>(() =>
    Promise.resolve({ ok: true }),
  ),
)

vi.mock('electron', () => ({
  app: {
    get isPackaged() {
      return appState.isPackaged
    },
    getVersion: () => '0.1.0',
    getPath: () => appState.exePath,
    quit: () => appQuit(),
  },
  shell: {
    openExternal: (url: string) => openExternal(url),
  },
  dialog: {
    showMessageBox: (opts: unknown) => showMessageBox(opts),
  },
}))

vi.mock('../src/main/mac-zip-updater', async () => {
  const actual = await vi.importActual<typeof import('../src/main/mac-zip-updater')>(
    '../src/main/mac-zip-updater',
  )
  return {
    ...actual,
    prepareAndInstallMacZipUpdate: () => prepareMacZipMock(),
  }
})

vi.mock('node:fs', async () => {
  const actual = await vi.importActual<typeof import('node:fs')>('node:fs')
  return {
    ...actual,
    readFileSync: (...args: unknown[]) => {
      const target = String(args[0] ?? '')
      if (target.endsWith('app-update.yml')) {
        return readFileSyncMock(...args)
      }
      return actual.readFileSync(...(args as Parameters<typeof actual.readFileSync>))
    },
  }
})

type Listener = (...args: unknown[]) => unknown

const updaterState = {
  listeners: new Map<string, Listener>(),
  autoDownload: false,
  autoInstallOnAppQuit: false,
  disableDifferentialDownload: false,
  channel: null as string | null,
  allowDowngrade: false,
  installDirectory: undefined as string | undefined,
}
const checkForUpdates = vi.fn(() => Promise.resolve(null))
const checkForUpdatesAndNotify = vi.fn(() => checkForUpdates())
const downloadUpdate = vi.fn<(token?: FakeCancellationToken) => Promise<unknown>>(() =>
  Promise.resolve([]),
)
class FakeCancellationToken {
  cancelled = false
  cancel(): void {
    this.cancelled = true
  }
}
const quitAndInstall = vi.fn()
const downloadedHelperClear = vi.fn(() => Promise.resolve())

vi.mock('electron-updater', () => ({
  CancellationToken: FakeCancellationToken,
  autoUpdater: {
    on: (event: string, listener: Listener) => {
      updaterState.listeners.set(event, listener)
    },
    checkForUpdates: () => checkForUpdates(),
    checkForUpdatesAndNotify: () => checkForUpdatesAndNotify(),
    downloadUpdate: (token?: FakeCancellationToken) => downloadUpdate(token),
    quitAndInstall: (...args: unknown[]) => quitAndInstall(...(args as [boolean, boolean])),
    downloadedUpdateHelper: {
      clear: () => downloadedHelperClear(),
    },
    set autoDownload(v: boolean) {
      updaterState.autoDownload = v
    },
    get autoDownload() {
      return updaterState.autoDownload
    },
    set autoInstallOnAppQuit(v: boolean) {
      updaterState.autoInstallOnAppQuit = v
    },
    set disableDifferentialDownload(v: boolean) {
      updaterState.disableDifferentialDownload = v
    },
    set channel(v: string | null) {
      updaterState.channel = v
      updaterState.allowDowngrade = true
    },
    get channel() {
      return updaterState.channel
    },
    set allowDowngrade(v: boolean) {
      updaterState.allowDowngrade = v
    },
    get allowDowngrade() {
      return updaterState.allowDowngrade
    },
    set installDirectory(v: string | undefined) {
      updaterState.installDirectory = v
    },
    get installDirectory() {
      return updaterState.installDirectory
    },
  },
}))

interface UpdateActions {
  onDownload: () => void | Promise<void>
  onInstall: () => void | Promise<void>
  onLater: () => void
  onOpenDownload: () => void
}

const showUpdateWindow =
  vi.fn<(parent: unknown, state: UpdateUiState, actions: UpdateActions) => void>()
const syncUpdateState = vi.fn<(state: UpdateUiState, actions?: UpdateActions) => void>()
const pushUpdateState = vi.fn<(patch: Partial<UpdateUiState>) => void>()
const closeUpdateWindow = vi.fn()
const setManualCheckHandler = vi.fn()
const setOpenDownloadFallback = vi.fn()

vi.mock('../src/main/update-window', () => ({
  showUpdateWindow: (...args: [unknown, UpdateUiState, UpdateActions]) => showUpdateWindow(...args),
  syncUpdateState: (state: UpdateUiState, actions?: UpdateActions) =>
    syncUpdateState(state, actions),
  pushUpdateState: (patch: Partial<UpdateUiState>) => pushUpdateState(patch),
  closeUpdateWindow: () => closeUpdateWindow(),
  isUpdateWindowOpen: () => false,
  setUpdateParentWindow: () => {},
  setManualCheckHandler: (fn: unknown) => setManualCheckHandler(fn),
  setOpenDownloadFallback: (fn: unknown) => setOpenDownloadFallback(fn),
  clearUpdateState: () => closeUpdateWindow(),
}))

const RECHECK_INTERVAL_MS = 4 * 60 * 60 * 1000

let platformSpy: { restore: () => void } | null = null
const tempDirs: string[] = []
const WIN_TEST_KEYS = generateKeyPairSync('ed25519', {
  publicKeyEncoding: { type: 'spki', format: 'pem' },
  privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
})

import {
  buildUpdateManifestSigningMessage,
  type SignedUpdateManifest,
} from '../src/shared/update-signing'

function createSignedFakeExe(options?: {
  withSig?: boolean
  signingPrivateKey?: string
  version?: string
  platform?: 'win32' | 'darwin' | 'linux'
  fileName?: string
}): {
  dir: string
  exeFile: string
  sigFile: string
  updateInfoFile: string
  payload: Buffer
  sha512: string
  sigB64: string
} {
  const dir = mkdtempSync(join(tmpdir(), 'win-updater-test-'))
  tempDirs.push(dir)
  const fileName = options?.fileName ?? 'DT-Office-Setup-1.0.1.exe'
  const exeFile = join(dir, fileName)
  const sigFile = `${exeFile}.sig`
  const updateInfoFile = join(dir, 'update-info.json')
  const payload = Buffer.from('fake-windows-nsis-installer-binary-payload')
  writeFileSync(exeFile, payload)
  writeFileSync(updateInfoFile, JSON.stringify({ fileName }), 'utf8')
  const sha512 = createHash('sha512').update(payload).digest('base64')
  const unsigned: Omit<SignedUpdateManifest, 'signature'> = {
    v: 1,
    platform: options?.platform ?? 'win32',
    version: options?.version ?? '1.0.1',
    file: fileName,
    size: payload.length,
    sha512,
  }
  const message = buildUpdateManifestSigningMessage(unsigned)
  const signature = sign(
    null,
    Buffer.from(message, 'utf8'),
    options?.signingPrivateKey ?? WIN_TEST_KEYS.privateKey,
  ).toString('base64')
  const sigB64 = `${JSON.stringify({ ...unsigned, signature }, null, 2)}\n`
  if (options?.withSig !== false) {
    writeFileSync(sigFile, sigB64, 'utf8')
  }
  return { dir, exeFile, sigFile, updateInfoFile, payload, sha512, sigB64 }
}

function setPlatform(platform: string): void {
  const original = Object.getOwnPropertyDescriptor(process, 'platform')!
  Object.defineProperty(process, 'platform', { value: platform })
  platformSpy = {
    restore: () => Object.defineProperty(process, 'platform', original),
  }
}

async function loadUpdater() {
  return import('../src/main/updater')
}

async function flushAsync(): Promise<void> {
  for (let i = 0; i < 10; i++) await Promise.resolve()
}

function lastSyncedState(): UpdateUiState {
  return syncUpdateState.mock.calls.at(-1)![0]
}

function lastSyncedActions(): UpdateActions {
  return syncUpdateState.mock.calls.at(-1)![1]!
}

beforeEach(() => {
  vi.resetModules()
  vi.useFakeTimers()
  appState.isPackaged = true
  appState.exePath = '/Applications/DTOffice.app/Contents/MacOS/DTOffice'
  delete process.env.DTOFFICE_FAKE_UPDATE
  updaterState.listeners.clear()
  updaterState.autoDownload = false
  updaterState.autoInstallOnAppQuit = false
  updaterState.disableDifferentialDownload = false
  updaterState.channel = null
  updaterState.allowDowngrade = false
  updaterState.installDirectory = undefined
  checkForUpdates.mockReset()
  checkForUpdates.mockImplementation(() => Promise.resolve(null))
  checkForUpdatesAndNotify.mockClear()
  downloadUpdate.mockReset()
  downloadUpdate.mockImplementation(() => Promise.resolve([]))
  quitAndInstall.mockClear()
  downloadedHelperClear.mockClear()
  appQuit.mockClear()
  prepareMacZipMock.mockReset()
  prepareMacZipMock.mockImplementation(() => Promise.resolve({ ok: true }))
  showUpdateWindow.mockClear()
  syncUpdateState.mockClear()
  pushUpdateState.mockClear()
  closeUpdateWindow.mockClear()
  setManualCheckHandler.mockClear()
  setOpenDownloadFallback.mockClear()
  openExternal.mockClear()
  showMessageBox.mockReset()
  showMessageBox.mockImplementation(() => Promise.resolve({ response: 0 }))
  readFileSyncMock.mockReset()
  readFileSyncMock.mockImplementation(() => {
    throw new Error('no app-update.yml')
  })
  setPlatform('darwin')
})

afterEach(() => {
  vi.useRealTimers()
  platformSpy?.restore()
  platformSpy = null
  delete process.env.DTOFFICE_FAKE_UPDATE
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('initAutoUpdater', () => {
  it('does nothing in unpacked (dev) runs without the fake-update env', async () => {
    appState.isPackaged = false
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    vi.advanceTimersByTime(RECHECK_INTERVAL_MS)
    expect(updaterState.listeners.size).toBe(0)
    expect(checkForUpdatesAndNotify).not.toHaveBeenCalled()
    expect(showUpdateWindow).not.toHaveBeenCalled()
    expect(setManualCheckHandler).toHaveBeenCalledTimes(1)
  })

  it('does nothing on unsupported platforms', async () => {
    platformSpy?.restore()
    setPlatform('linux')
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    vi.advanceTimersByTime(RECHECK_INTERVAL_MS)
    expect(updaterState.listeners.size).toBe(0)
    expect(checkForUpdatesAndNotify).not.toHaveBeenCalled()
  })

  it('configures autoDownload and calls checkForUpdatesAndNotify on startup', async () => {
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    expect(updaterState.autoDownload).toBe(true)
    expect(updaterState.autoInstallOnAppQuit).toBe(true)
    expect(updaterState.disableDifferentialDownload).toBe(true)
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(1)
  })

  it('re-checks on the periodic interval', async () => {
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(1)
    vi.advanceTimersByTime(RECHECK_INTERVAL_MS)
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(2)
  })

  it('skips background checks while automatic checking is off, and resumes when it is back on', async () => {
    let auto = false
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(
      () => null,
      'stable',
      () => auto,
    )
    vi.advanceTimersByTime(RECHECK_INTERVAL_MS)
    expect(checkForUpdatesAndNotify).not.toHaveBeenCalled()
    // an explicit check still asks the feed
    void checkForUpdatesNow({ fromSettings: true })
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(1)
    auto = true
    vi.advanceTimersByTime(RECHECK_INTERVAL_MS)
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(2)
  })

  it('is idempotent across repeated init calls', async () => {
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    initAutoUpdater(() => null)
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(1)
  })

  it('pushes available, downloading progress, and downloaded states to React via IPC', async () => {
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    updaterState.listeners.get('update-available')!({ version: '0.2.0' })
    expect(syncUpdateState).toHaveBeenCalledTimes(1)
    const state = lastSyncedState()
    expect(state.phase).toBe('available')
    expect(state.version).toBe('0.2.0')
    expect(state.currentVersion).toBe('0.1.0')
    expect(state.percent).toBe(0)

    updaterState.listeners.get('download-progress')!({
      percent: 42,
      bytesPerSecond: 1024,
      transferred: 420,
      total: 1000,
    })
    expect(pushUpdateState).toHaveBeenCalledWith({
      phase: 'downloading',
      percent: 42,
      bytesPerSecond: 1024,
      transferred: 420,
      total: 1000,
    })

    updaterState.listeners.get('update-downloaded')!({ version: '0.2.0' })
    expect(pushUpdateState).toHaveBeenCalledWith({ phase: 'downloaded', percent: 100 })
  })

  it('opens the separate update window when an editor tab hides Home', async () => {
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(
      () => null,
      'stable',
      () => true,
      () => false,
      () => false,
    )
    updaterState.listeners.get('update-available')!({ version: '0.2.0' })
    expect(showUpdateWindow).toHaveBeenCalledTimes(1)
    updaterState.listeners.get('update-downloaded')!({ version: '0.2.0' })
    expect(showUpdateWindow).toHaveBeenCalledTimes(2)
  })

  it('surfaces a failed download as the error phase', async () => {
    downloadUpdate.mockImplementation(() => Promise.reject(new Error('offline')))
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    updaterState.listeners.get('update-available')!({ version: '0.2.0' })
    updaterState.listeners.get('error')!(new Error('offline'))
    expect(pushUpdateState).toHaveBeenCalledWith({ phase: 'error', error: 'offline' })
  })

  it('closes the window and installs on restart when the user confirms', async () => {
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    updaterState.listeners.get('update-available')!({ version: '0.2.0' })
    updaterState.listeners.get('update-downloaded')!({ version: '0.2.0' })
    lastSyncedActions().onInstall()
    expect(closeUpdateWindow).toHaveBeenCalledTimes(1)
    expect(quitAndInstall).not.toHaveBeenCalled()
    vi.advanceTimersByTime(0)
    expect(quitAndInstall).toHaveBeenCalledWith(true, true)
  })

  it('swallows background check failures quietly', async () => {
    checkForUpdates.mockImplementation(() => Promise.reject(new Error('offline')))
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    await flushAsync()
    expect(showUpdateWindow).not.toHaveBeenCalled()
    expect(syncUpdateState).not.toHaveBeenCalled()
  })

  it('defaults to the stable (latest) feed channel and disables downgrade', async () => {
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    expect(updaterState.channel).toBe('latest')
    expect(updaterState.allowDowngrade).toBe(false)
    expect(updaterState.installDirectory).toBeUndefined()
  })

  it('pins installDirectory to the running executable directory on Windows for in-place upgrades', async () => {
    platformSpy?.restore()
    setPlatform('win32')
    appState.exePath = 'D:\\CustomApps\\DTOffice\\DTOffice.exe'
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    expect(updaterState.installDirectory).toBe('D:\\CustomApps\\DTOffice')
  })

  it('applyUpdateChannel switches the feed and re-checks immediately', async () => {
    const { initAutoUpdater, applyUpdateChannel } = await loadUpdater()
    initAutoUpdater(() => null)
    expect(checkForUpdates).toHaveBeenCalledTimes(1)
    applyUpdateChannel('beta')
    expect(updaterState.channel).toBe('beta')
    expect(updaterState.allowDowngrade).toBe(false)
    expect(checkForUpdates).toHaveBeenCalledTimes(2)
    applyUpdateChannel('stable')
    expect(updaterState.channel).toBe('latest')
    expect(updaterState.allowDowngrade).toBe(false)
    expect(checkForUpdates).toHaveBeenCalledTimes(3)
  })

  it('applyUpdateChannel drops a downloaded package of the previous channel', async () => {
    const { initAutoUpdater, applyUpdateChannel } = await loadUpdater()
    initAutoUpdater(() => null)
    const available = updaterState.listeners.get('update-available')!
    available({ version: '0.2.0' })
    updaterState.listeners.get('update-downloaded')!({ version: '0.2.0' })
    expect(updaterState.autoInstallOnAppQuit).toBe(true)

    applyUpdateChannel('beta')
    expect(updaterState.autoInstallOnAppQuit).toBe(false)
    lastSyncedActions().onInstall()
    vi.advanceTimersByTime(0)
    expect(quitAndInstall).not.toHaveBeenCalled()

    available({ version: '0.3.0-beta.1' })
    expect(lastSyncedState().phase).toBe('available')
    expect(lastSyncedState().version).toBe('0.3.0-beta.1')
    // a late completion of the old channel's download is ignored
    const callsBefore = pushUpdateState.mock.calls.length
    updaterState.listeners.get('update-downloaded')!({ version: '0.2.0' })
    expect(pushUpdateState).toHaveBeenCalledTimes(callsBefore)
    updaterState.listeners.get('update-downloaded')!({ version: '0.3.0-beta.1' })
    expect(pushUpdateState).toHaveBeenLastCalledWith({ phase: 'downloaded', percent: 100 })
    expect(updaterState.autoInstallOnAppQuit).toBe(true)
    lastSyncedActions().onInstall()
    vi.advanceTimersByTime(0)
    expect(quitAndInstall).toHaveBeenCalledWith(true, true)
  })
})

describe('manual download fallback', () => {
  const macFiles = [
    { url: 'GenOffice-0.2.0-arm64.zip' },
    { url: 'GenOffice-0.2.0.zip' },
    { url: 'GenOffice-0.2.0-arm64.dmg' },
    { url: 'GenOffice-0.2.0.dmg' },
  ]

  function setArch(arch: string): () => void {
    const original = Object.getOwnPropertyDescriptor(process, 'arch')!
    Object.defineProperty(process, 'arch', { value: arch })
    return () => Object.defineProperty(process, 'arch', original)
  }

  async function failTwiceIntoManual(files: { url: string }[]): Promise<UpdateActions> {
    downloadUpdate.mockImplementation(() => Promise.reject(new Error('team id changed')))
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)
    updaterState.listeners.get('update-available')!({ version: '0.2.0', files })
    const actions = lastSyncedActions()
    updaterState.listeners.get('error')!(new Error('team id changed'))
    expect(pushUpdateState).toHaveBeenCalledWith({ phase: 'error', error: 'team id changed' })
    actions.onDownload()
    await flushAsync()
    expect(pushUpdateState).toHaveBeenCalledWith({ phase: 'manual', error: 'team id changed' })
    return actions
  }

  it('opens the feed-derived installer matching channel base URL and arm64 arch', async () => {
    Object.defineProperty(process, 'resourcesPath', { value: '/res', configurable: true })
    readFileSyncMock.mockReturnValue('provider: generic\nurl: https://cdn.example.com/mac/\n')
    const restoreArch = setArch('arm64')
    try {
      const actions = await failTwiceIntoManual(macFiles)
      actions.onOpenDownload()
      expect(openExternal).toHaveBeenCalledWith(
        'https://cdn.example.com/mac/GenOffice-0.2.0-arm64.dmg',
      )
    } finally {
      restoreArch()
    }
  })

  it('resolves GitHub Releases URL when app-update.yml uses github provider', async () => {
    Object.defineProperty(process, 'resourcesPath', { value: '/res', configurable: true })
    readFileSyncMock.mockReturnValue('provider: github\nowner: myuser\nrepo: dt-office\n')
    const actions = await failTwiceIntoManual(macFiles)
    actions.onOpenDownload()
    expect(openExternal).toHaveBeenCalledWith('https://github.com/myuser/dt-office/releases/latest')
  })

  it('falls back to the default GitHub release page when app-update.yml is unreadable', async () => {
    const actions = await failTwiceIntoManual([
      { url: 'https://attacker.example/GenOffice-0.2.0-arm64.dmg' },
    ])
    actions.onOpenDownload()
    expect(openExternal).toHaveBeenCalledWith(
      'https://github.com/dtoffice1921/DT-Office/releases/latest',
    )
  })
})

describe('checkForUpdatesNow (Settings & Help manual check)', () => {
  function lastDialogOpts(): { type: string; message: string; buttons: string[] } {
    return showMessageBox.mock.calls.at(-1)![0] as never
  }

  it('returns unsupported in dev mode from Settings without popping up a native dialog', async () => {
    appState.isPackaged = false
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(() => null)

    const result = await checkForUpdatesNow({ fromSettings: true })

    expect(result.outcome).toBe('unsupported')
    expect(showMessageBox).not.toHaveBeenCalled()
    expect(checkForUpdatesAndNotify).not.toHaveBeenCalled()
  })

  it('points installs without a self-update mechanism at the download page from Help menu', async () => {
    appState.isPackaged = false
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(() => null)
    showMessageBox.mockImplementation(() => Promise.resolve({ response: 1 }))

    await checkForUpdatesNow()

    expect(showMessageBox).toHaveBeenCalledTimes(1)
    expect(lastDialogOpts().buttons.length).toBe(2)
    expect(openExternal).toHaveBeenCalledWith(
      'https://github.com/dtoffice1921/DT-Office/releases/latest',
    )
  })

  it('reports up-to-date inline for Settings manual checks without native dialog', async () => {
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(() => null)
    checkForUpdates.mockImplementation(() => Promise.resolve({ isUpdateAvailable: false } as never))

    const result = await checkForUpdatesNow({ fromSettings: true })

    expect(result.outcome).toBe('up-to-date')
    expect(lastSyncedState().phase).toBe('up-to-date')
    expect(showMessageBox).not.toHaveBeenCalled()
  })

  it('shows native up-to-date dialog when called from Help menu', async () => {
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(() => null)
    checkForUpdates.mockImplementation(() => Promise.resolve({ isUpdateAvailable: false } as never))

    await checkForUpdatesNow()

    expect(showMessageBox).toHaveBeenCalledTimes(1)
    expect(lastDialogOpts().type).toBe('info')
    expect(lastDialogOpts().message).toContain('0.1.0')
  })

  it('returns error state without native dialog when Settings manual check fails', async () => {
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(() => null)
    checkForUpdates.mockImplementation(() => Promise.reject(new Error('network error')))

    const result = await checkForUpdatesNow({ fromSettings: true })

    expect(result.outcome).toBe('error')
    expect(result.error).toBe('network error')
    expect(lastSyncedState().phase).toBe('error')
    expect(showMessageBox).not.toHaveBeenCalled()
  })

  it('ignores duplicate clicks while checking and returns busy', async () => {
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(() => null)
    checkForUpdatesAndNotify.mockClear()
    let resolveCheck!: (value: null) => void
    checkForUpdates.mockImplementationOnce(
      () =>
        new Promise((resolve) => {
          resolveCheck = resolve
        }),
    )
    const pending = checkForUpdatesNow({ fromSettings: true })
    const second = await checkForUpdatesNow({ fromSettings: true })
    expect(second.outcome).toBe('busy')
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(1)
    resolveCheck(null)
    await pending
  })

  it('aborts quitAndInstall when unsaved documents confirmation is cancelled and recovers on retry', async () => {
    const confirmBeforeInstall = vi.fn<() => Promise<boolean>>()
    confirmBeforeInstall.mockResolvedValueOnce(false).mockResolvedValueOnce(true)
    setPlatform('win32')
    appState.exePath = 'C:\\Program Files\\DTOffice\\DTOffice.exe'
    const fixture = createSignedFakeExe()
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(
      () => null,
      'stable',
      () => true,
      () => false,
      () => true,
      confirmBeforeInstall,
      undefined,
      {
        publicKeys: [WIN_TEST_KEYS.publicKey],
        fetchSignature: async () => null,
      },
    )
    expect(updaterState.autoInstallOnAppQuit).toBe(false)

    const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
    updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
    await updaterState.listeners.get('update-downloaded')!({
      version: '1.0.1',
      files,
      downloadedFile: fixture.exeFile,
    })
    expect(updaterState.autoInstallOnAppQuit).toBe(false)

    await lastSyncedActions().onInstall()
    vi.advanceTimersByTime(0)
    expect(confirmBeforeInstall).toHaveBeenCalledTimes(1)
    expect(quitAndInstall).not.toHaveBeenCalled()

    await lastSyncedActions().onInstall()
    vi.advanceTimersByTime(0)
    expect(confirmBeforeInstall).toHaveBeenCalledTimes(2)
    expect(quitAndInstall).toHaveBeenCalledWith(true, true)
  })

  it('installs Windows .exe only when Ed25519 signature is valid and re-verifies before quitAndInstall', async () => {
    setPlatform('win32')
    appState.exePath = 'C:\\Program Files\\DTOffice\\DTOffice.exe'
    const fixture = createSignedFakeExe({ withSig: false })
    const fetchSig = vi.fn(async () => fixture.sigB64)
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(
      () => null,
      'stable',
      () => true,
      () => false,
      () => true,
      undefined,
      undefined,
      {
        publicKeys: [WIN_TEST_KEYS.publicKey],
        fetchSignature: fetchSig,
      },
    )
    expect(updaterState.autoInstallOnAppQuit).toBe(false)

    const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
    updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
    const downloadPromise = updaterState.listeners.get('update-downloaded')!({
      version: '1.0.1',
      files,
      downloadedFile: fixture.exeFile,
    })
    // Immediately enters 'verifying' and locks Restart & Install until check (i) completes.
    expect(pushUpdateState).toHaveBeenLastCalledWith({ phase: 'verifying', percent: 100 })
    await lastSyncedActions().onInstall()
    expect(quitAndInstall).not.toHaveBeenCalled()

    await downloadPromise

    expect(fetchSig).toHaveBeenCalledWith(
      'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT-Office-Setup-1.0.1.exe.sig',
      [],
    )
    expect(updaterState.autoInstallOnAppQuit).toBe(false)
    expect(existsSync(fixture.sigFile)).toBe(true)
    expect(readFileSync(fixture.sigFile, 'utf8')).toBe(fixture.sigB64)
    expect(pushUpdateState).toHaveBeenLastCalledWith({ phase: 'downloaded', percent: 100 })

    await lastSyncedActions().onInstall()
    vi.advanceTimersByTime(0)
    expect(quitAndInstall).toHaveBeenCalledWith(true, true)
  })

  it('derives .sig URLs from app-update.yml/latest.yml handling spaces, dots, %20, and GitHub dot normalization', async () => {
    setPlatform('win32')
    appState.exePath = 'C:\\Program Files\\DTOffice\\DTOffice.exe'
    readFileSyncMock.mockImplementation(() =>
      ['provider: github', 'owner: acme', 'repo: dt-office'].join('\n'),
    )
    const fixture = createSignedFakeExe({ fileName: 'DTOffice Setup 1.0.1.exe', withSig: false })
    const requestedUrls: string[] = []
    const fetchSig = vi.fn(async (url: string) => {
      requestedUrls.push(url)
      // Return valid .sig only on GitHub dot-normalized URL
      if (url.endsWith('/DT.Office.Setup.1.0.1.exe.sig')) return fixture.sigB64
      return null
    })
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(
      () => null,
      'stable',
      () => true,
      () => false,
      () => true,
      undefined,
      undefined,
      {
        publicKeys: [WIN_TEST_KEYS.publicKey],
        fetchSignature: fetchSig,
      },
    )

    // Pre-encoded %20 entry from latest.yml: must not double-encode to %2520, and tries dot fallback
    const files = [{ url: 'DT%20Office%20Setup%201.0.1.exe', sha512: fixture.sha512 }]
    updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
    await updaterState.listeners.get('update-downloaded')!({
      version: '1.0.1',
      files,
      downloadedFile: fixture.exeFile,
    })

    expect(requestedUrls).toEqual([
      'https://github.com/acme/dt-office/releases/download/v1.0.1/DT%20Office%20Setup%201.0.1.exe.sig',
      'https://github.com/acme/dt-office/releases/download/v1.0.1/DT.Office.Setup.1.0.1.exe.sig',
    ])
    expect(pushUpdateState).toHaveBeenLastCalledWith({ phase: 'downloaded', percent: 100 })
  })

  it('fails closed on Windows when UPDATE_PUBLIC_KEYS is empty, signature is wrong, missing, or .exe is tampered by 1 byte', async () => {
    // 1. Empty UPDATE_PUBLIC_KEYS (production default when no keys are embedded)
    {
      setPlatform('win32')
      appState.exePath = 'C:\\Program Files\\DTOffice\\DTOffice.exe'
      const fixture = createSignedFakeExe()
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        { fetchSignature: async () => null },
      )
      const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(existsSync(fixture.sigFile)).toBe(false)
      expect(existsSync(fixture.updateInfoFile)).toBe(false)
      expect(downloadedHelperClear).toHaveBeenCalled()
      expect(pushUpdateState.mock.calls.at(-1)?.[0]).toMatchObject({ phase: 'error' })
      expect(quitAndInstall).not.toHaveBeenCalled()
    }

    // 2. Wrong Ed25519 signature
    {
      vi.resetModules()
      platformSpy?.restore()
      setPlatform('win32')
      const wrongKeys = generateKeyPairSync('ed25519', {
        publicKeyEncoding: { type: 'spki', format: 'pem' },
        privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
      })
      const fixture = createSignedFakeExe({ signingPrivateKey: wrongKeys.privateKey })
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        { publicKeys: [WIN_TEST_KEYS.publicKey], fetchSignature: async () => null },
      )
      const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(quitAndInstall).not.toHaveBeenCalled()
    }

    // 3. Missing .sig
    {
      vi.resetModules()
      platformSpy?.restore()
      setPlatform('win32')
      const fixture = createSignedFakeExe({ withSig: false })
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        { publicKeys: [WIN_TEST_KEYS.publicKey], fetchSignature: async () => null },
      )
      const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(quitAndInstall).not.toHaveBeenCalled()
    }

    // 4. .exe modified by 1 byte even when SHA-512 matches forged YAML digest
    {
      vi.resetModules()
      platformSpy?.restore()
      setPlatform('win32')
      const fixture = createSignedFakeExe()
      const tampered = Buffer.from(fixture.payload)
      tampered[0] ^= 0x01
      writeFileSync(fixture.exeFile, tampered)
      const tamperedSha512 = createHash('sha512').update(tampered).digest('base64')
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        { publicKeys: [WIN_TEST_KEYS.publicKey], fetchSignature: async () => null },
      )
      const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: tamperedSha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(quitAndInstall).not.toHaveBeenCalled()
    }

    // 5. Replayed old signed manifest (signed 1.0.1 replayed as 2.0.0 in feed)
    {
      vi.resetModules()
      platformSpy?.restore()
      setPlatform('win32')
      const fixture = createSignedFakeExe({ version: '1.0.1' })
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        { publicKeys: [WIN_TEST_KEYS.publicKey], fetchSignature: async () => null },
      )
      const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '2.0.0', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '2.0.0',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(quitAndInstall).not.toHaveBeenCalled()
    }

    // 6. Cross-platform replay (darwin signed manifest presented on win32)
    {
      vi.resetModules()
      platformSpy?.restore()
      setPlatform('win32')
      const fixture = createSignedFakeExe({ platform: 'darwin' })
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        { publicKeys: [WIN_TEST_KEYS.publicKey], fetchSignature: async () => null },
      )
      const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(quitAndInstall).not.toHaveBeenCalled()
    }
  })

  it('blocks Windows quitAndInstall and deletes cached .exe if tampered between download and install', async () => {
    setPlatform('win32')
    appState.exePath = 'C:\\Program Files\\DTOffice\\DTOffice.exe'
    const fixture = createSignedFakeExe()
    const onInstallFailed = vi.fn()
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(
      () => null,
      'stable',
      () => true,
      () => false,
      () => true,
      undefined,
      onInstallFailed,
      { publicKeys: [WIN_TEST_KEYS.publicKey], fetchSignature: async () => null },
    )
    const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
    updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
    await updaterState.listeners.get('update-downloaded')!({
      version: '1.0.1',
      files,
      downloadedFile: fixture.exeFile,
    })
    expect(updaterState.autoInstallOnAppQuit).toBe(false)

    // Attacker modifies 1 byte in cached pending installer right before quitAndInstall
    const swapped = Buffer.from(fixture.payload)
    swapped[swapped.length - 1] ^= 0xff
    writeFileSync(fixture.exeFile, swapped)

    await lastSyncedActions().onInstall()
    vi.advanceTimersByTime(0)

    expect(quitAndInstall).not.toHaveBeenCalled()
    expect(onInstallFailed).toHaveBeenCalledTimes(1)
    expect(updaterState.autoInstallOnAppQuit).toBe(false)
    expect(existsSync(fixture.exeFile)).toBe(false)
    expect(existsSync(fixture.sigFile)).toBe(false)
    expect(existsSync(fixture.updateInfoFile)).toBe(false)
    expect(pushUpdateState.mock.calls.at(-1)?.[0]).toMatchObject({ phase: 'error' })
  })

  it('rejects Windows version downgrades and untrusted/HTTP download URLs', async () => {
    setPlatform('win32')
    appState.exePath = 'C:\\Program Files\\DTOffice\\DTOffice.exe'
    const fixture = createSignedFakeExe()
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(
      () => null,
      'stable',
      () => true,
      () => false,
      () => true,
      undefined,
      undefined,
      { publicKeys: [WIN_TEST_KEYS.publicKey], fetchSignature: async () => null },
    )

    // Downgrade (0.0.9 <= 0.1.0)
    updaterState.listeners.get('update-available')!({
      version: '0.0.9',
      files: [{ url: 'DT-Office-Setup-0.0.9.exe', sha512: fixture.sha512 }],
    })
    expect(syncUpdateState).not.toHaveBeenCalled()

    // Untrusted HTTP / foreign host even with valid .sig
    const evilFiles = [
      { url: 'http://evil.example.com/DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 },
    ]
    updaterState.listeners.get('update-available')!({ version: '1.0.1', files: evilFiles })
    await updaterState.listeners.get('update-downloaded')!({
      version: '1.0.1',
      files: evilFiles,
      downloadedFile: fixture.exeFile,
    })
    expect(updaterState.autoInstallOnAppQuit).toBe(false)
    expect(pushUpdateState.mock.calls.at(-1)?.[0]).toMatchObject({ phase: 'error' })
    expect(quitAndInstall).not.toHaveBeenCalled()
  })

  it('installs verified macOS ZIP in-place when Squirrel.Mac rejects adhoc code signature', async () => {
    setPlatform('darwin')
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)

    const files = [{ url: 'DT-Office-1.0.1-arm64-mac.zip', sha512: 'sha512val==' }]
    updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
    updaterState.listeners.get('update-downloaded')!({
      version: '1.0.1',
      files,
      downloadedFile: '/tmp/DT-Office-1.0.1-arm64-mac.zip',
    })
    updaterState.listeners.get('error')!(
      new Error('Could not get code signature for running application'),
    )
    expect(pushUpdateState).toHaveBeenLastCalledWith({ phase: 'downloaded', percent: 100 })

    await lastSyncedActions().onInstall()
    await flushAsync()
    expect(prepareMacZipMock).toHaveBeenCalledTimes(1)
    expect(appQuit).toHaveBeenCalledTimes(1)
    expect(quitAndInstall).not.toHaveBeenCalled()
  })

  it('surfaces macOS fallback install errors instead of silently doing nothing', async () => {
    setPlatform('darwin')
    prepareMacZipMock.mockResolvedValue({
      ok: false,
      reason: 'not-writable',
      error: 'Write permission denied',
    })
    const { initAutoUpdater } = await loadUpdater()
    initAutoUpdater(() => null)

    const files = [{ url: 'DT-Office-1.0.1-arm64-mac.zip', sha512: 'sha512val==' }]
    updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
    updaterState.listeners.get('update-downloaded')!({
      version: '1.0.1',
      files,
      downloadedFile: '/tmp/DT-Office-1.0.1-arm64-mac.zip',
    })
    updaterState.listeners.get('error')!(new Error('Code signature validation failed'))

    await lastSyncedActions().onInstall()
    await flushAsync()
    expect(appQuit).not.toHaveBeenCalled()
    expect(pushUpdateState).toHaveBeenLastCalledWith({
      phase: 'manual',
      error: 'Write permission denied',
    })
  })

  it('retries update check instead of downloadUpdate when prior check failed with no seen version', async () => {
    const { initAutoUpdater, checkForUpdatesNow } = await loadUpdater()
    initAutoUpdater(() => null)
    checkForUpdates.mockRejectedValueOnce(new Error('offline'))

    const failed = await checkForUpdatesNow({ fromSettings: true })
    expect(failed.outcome).toBe('error')

    checkForUpdates.mockResolvedValueOnce({ isUpdateAvailable: false } as never)
    lastSyncedActions().onDownload()
    await flushAsync()
    expect(downloadUpdate).not.toHaveBeenCalled()
    expect(checkForUpdatesAndNotify).toHaveBeenCalledTimes(3)
  })

  it('ignores injected testHooks (including testHooks.publicKeys and fetchSignature) when NODE_ENV !== test', async () => {
    setPlatform('win32')
    appState.exePath = 'C:\\Program Files\\DTOffice\\DTOffice.exe'
    const fixture = createSignedFakeExe()
    const hookFetch = vi.fn(async () => fixture.sigB64)
    const hookRemove = vi.fn(async () => {})
    const origEnv = process.env.NODE_ENV
    try {
      process.env.NODE_ENV = 'production'
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        {
          publicKeys: [WIN_TEST_KEYS.publicKey],
          fetchSignature: hookFetch,
          removeFile: hookRemove,
        },
      )
      const files = [{ url: 'DT-Office-Setup-1.0.1.exe', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      // Since testHooks.publicKeys was ignored in production, empty UPDATE_PUBLIC_KEYS failed closed
      expect(hookFetch).not.toHaveBeenCalled()
      expect(hookRemove).not.toHaveBeenCalled()
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(quitAndInstall).not.toHaveBeenCalled()
    } finally {
      process.env.NODE_ENV = origEnv
    }
  })

  it('enforces Ed25519 signature verification for Linux AppImage updates and disables autoInstallOnAppQuit', async () => {
    setPlatform('linux')
    const prevAppImage = process.env.APPIMAGE
    process.env.APPIMAGE = '/opt/DTOffice/DTOffice.AppImage'
    try {
      const fixture = createSignedFakeExe({
        platform: 'linux',
        fileName: 'DTOffice-1.0.1.AppImage',
      })
      const fetchSig = vi.fn(async () => fixture.sigB64)
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        {
          publicKeys: [WIN_TEST_KEYS.publicKey],
          fetchSignature: fetchSig,
        },
      )
      expect(updaterState.autoInstallOnAppQuit).toBe(false)

      const files = [{ url: 'DTOffice-1.0.1.AppImage', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(pushUpdateState).toHaveBeenLastCalledWith({ phase: 'downloaded', percent: 100 })

      await lastSyncedActions().onInstall()
      vi.advanceTimersByTime(0)
      expect(quitAndInstall).toHaveBeenCalledWith(true, true)
    } finally {
      if (prevAppImage === undefined) delete process.env.APPIMAGE
      else process.env.APPIMAGE = prevAppImage
    }
  })

  it('fails closed on unsigned Linux AppImage updates', async () => {
    setPlatform('linux')
    const prevAppImage = process.env.APPIMAGE
    process.env.APPIMAGE = '/opt/DTOffice/DTOffice.AppImage'
    try {
      const fixture = createSignedFakeExe({
        platform: 'linux',
        fileName: 'DTOffice-1.0.1.AppImage',
        withSig: false,
      })
      const { initAutoUpdater } = await loadUpdater()
      initAutoUpdater(
        () => null,
        'stable',
        () => true,
        () => false,
        () => true,
        undefined,
        undefined,
        {
          publicKeys: [WIN_TEST_KEYS.publicKey],
          fetchSignature: async () => null,
        },
      )
      const files = [{ url: 'DTOffice-1.0.1.AppImage', sha512: fixture.sha512 }]
      updaterState.listeners.get('update-available')!({ version: '1.0.1', files })
      await updaterState.listeners.get('update-downloaded')!({
        version: '1.0.1',
        files,
        downloadedFile: fixture.exeFile,
      })
      expect(updaterState.autoInstallOnAppQuit).toBe(false)
      expect(existsSync(fixture.exeFile)).toBe(false)
      expect(quitAndInstall).not.toHaveBeenCalled()
    } finally {
      if (prevAppImage === undefined) delete process.env.APPIMAGE
      else process.env.APPIMAGE = prevAppImage
    }
  })
})
