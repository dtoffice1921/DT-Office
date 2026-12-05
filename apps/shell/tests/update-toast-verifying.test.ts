// @vitest-environment jsdom
import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { act } from 'react'
import { describe, expect, it, vi } from 'vitest'
import type { UpdateUiState } from '../src/shared/update-api'
import { UpdateToast } from '../src/renderer/src/UpdateToast'

function makeState(phase: UpdateUiState['phase'], error?: string): UpdateUiState {
  return {
    phase,
    version: '1.0.1',
    currentVersion: '0.1.0',
    percent: phase === 'verifying' || phase === 'downloaded' ? 100 : 40,
    ...(error ? { error } : {}),
    lang: 'en',
    strings: {
      title: 'Software Update',
      headline: 'A new version is available',
      desc: 'Update description',
      download: 'Update Now',
      later: 'Minimize',
      install: 'Restart & Install',
      downloading: 'Downloading update…',
      verifying: 'Verifying update signature…',
      failed: 'Update download failed.',
      retry: 'Retry',
      manualDesc: 'Download manually.',
      openDownload: 'Open Download Page',
    },
  }
}

describe('UpdateToast verifying lock (Phase 2.7)', () => {
  it('locks Restart & Install button while verifying, unlocks when downloaded, and displays errors', async () => {
    let stateListener: ((s: UpdateUiState | null) => void) | undefined
    const installUpdate = vi.fn(async () => {})
    ;(window as unknown as { aiOffice: unknown }).aiOffice = {
      getUpdateState: async () => makeState('verifying'),
      onUpdateStateChanged: (cb: (s: UpdateUiState | null) => void) => {
        stateListener = cb
        return () => {}
      },
      installUpdate,
    }

    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)

    await act(async () => {
      root.render(createElement(UpdateToast))
    })

    const btnDuringVerify = host.querySelector('.upd-toast-btn-primary') as HTMLButtonElement | null
    expect(btnDuringVerify).not.toBeNull()
    expect(btnDuringVerify!.disabled).toBe(true)
    expect(host.textContent).toContain('Verifying update signature…')

    await act(async () => {
      btnDuringVerify!.click()
    })
    expect(installUpdate).not.toHaveBeenCalled()

    // Error state surfaces clear error & removes Restart & Install
    await act(async () => {
      stateListener?.(makeState('error', 'Downloaded update failed Ed25519 signature verification.'))
    })
    expect(host.textContent).toContain('Ed25519 signature verification')

    // Downloaded state unlocks Restart & Install
    await act(async () => {
      stateListener?.(makeState('downloaded'))
    })
    const btnReady = host.querySelector('.upd-toast-btn-primary') as HTMLButtonElement | null
    expect(btnReady).not.toBeNull()
    expect(btnReady!.disabled).toBe(false)

    await act(async () => {
      btnReady!.click()
    })
    expect(installUpdate).toHaveBeenCalledTimes(1)

    await act(async () => {
      root.unmount()
    })
    host.remove()
  })
})
