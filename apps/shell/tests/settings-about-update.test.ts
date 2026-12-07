/**
 * @vitest-environment jsdom
 */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import type { Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { HomeApi } from '../src/shared/home-api'
import type { UpdateUiState } from '../src/shared/update-api'
import { LocaleProvider } from '../src/renderer/src/locale'
import { SettingsModal } from '../src/renderer/src/SettingsModal'

const actEnvironment = globalThis as typeof globalThis & {
  IS_REACT_ACT_ENVIRONMENT?: boolean
}
actEnvironment.IS_REACT_ACT_ENVIRONMENT = true

let host: HTMLDivElement
let root: Root

beforeEach(() => {
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
})

function makeState(patch: Partial<UpdateUiState> = {}): UpdateUiState {
  return {
    phase: 'downloaded',
    version: '1.0.1',
    currentVersion: '1.0.0',
    percent: 100,
    lang: 'en',
    strings: {
      title: 'Software Update',
      headline: 'Update ready',
      desc: 'New version available',
      download: 'Download',
      later: 'Later',
      install: 'Restart & install',
      downloading: 'Downloading…',
      failed: 'Download failed.',
      retry: 'Retry',
      manualDesc: 'Please install manually from Releases.',
      openDownload: 'View Releases',
    },
    ...patch,
  }
}

describe('Settings > About update controls', () => {
  it('displays Ready to install, disables duplicate clicks, and triggers installUpdate', async () => {
    let listener: ((state: UpdateUiState | null) => void) | null = null
    let resolveInstall!: () => void
    const installUpdate = vi.fn(
      () =>
        new Promise<void>((resolve) => {
          resolveInstall = resolve
        }),
    )
    const openDownloadPage = vi.fn(async () => {})
    window.aiOffice = {
      getTheme: async () => 'system',
      getDefaultSaveDir: async () => '',
      getAnalyticsEnabled: async () => true,
      getAiPanelPrefs: async () => ({ fontSize: 'default', spellcheck: true }),
      getUpdateChannel: async () => 'stable',
      getAppVersion: async () => '1.0.0',
      githubStars: async () => null,
      getUpdateState: async () => makeState(),
      onUpdateStateChanged: (fn: (state: UpdateUiState | null) => void) => {
        listener = fn
        return () => {}
      },
      installUpdate,
      openDownloadPage,
    } as unknown as HomeApi

    await act(async () => {
      root.render(
        createElement(
          LocaleProvider,
          { initial: 'en' },
          createElement(SettingsModal, {
            status: null,
            loggingOut: false,
            loginWaiting: false,
            loginUrl: null,
            urlCopied: false,
            onOpenLoginUrl: vi.fn(),
            onCopyLoginUrl: vi.fn(),
            onClose: vi.fn(),
            onLogin: vi.fn(),
            onLogout: vi.fn(),
          }),
        ),
      )
      await Promise.resolve()
    })

    const aboutBtn = Array.from(host.querySelectorAll<HTMLButtonElement>('.set-nav-item')).find(
      (btn) => btn.textContent?.includes('About'),
    )!
    await act(async () => {
      aboutBtn.click()
      await Promise.resolve()
    })

    expect(host.textContent).toContain('Ready to install v1.0.1')
    expect(host.textContent).toContain('v1.0.0 → v1.0.1')
    expect(host.textContent).toContain(
      'Derived from GenOffice (Copyright © 2026 Mainfunc, Inc. · Apache-2.0)',
    )

    const restartBtn = Array.from(host.querySelectorAll<HTMLButtonElement>('.set-update-btn')).find(
      (btn) => btn.textContent?.includes('Restart & install'),
    )!
    expect(restartBtn).toBeTruthy()

    await act(async () => {
      restartBtn.click()
      restartBtn.click()
      await Promise.resolve()
    })
    expect(installUpdate).toHaveBeenCalledTimes(1)

    await act(async () => {
      listener?.(makeState({ phase: 'manual', error: 'Write permission denied' }))
      resolveInstall()
      await Promise.resolve()
    })
    expect(host.textContent).toContain('Update failed')
    expect(host.textContent).toContain('Write permission denied')
    const releasesBtn = Array.from(
      host.querySelectorAll<HTMLButtonElement>('.set-update-btn'),
    ).find((btn) => btn.textContent?.includes('View Releases'))!
    expect(releasesBtn).toBeTruthy()
    await act(async () => {
      releasesBtn.click()
      await Promise.resolve()
    })
    expect(openDownloadPage).toHaveBeenCalledTimes(1)
  })
})
