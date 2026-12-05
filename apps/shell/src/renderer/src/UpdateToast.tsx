import { useEffect, useState } from 'react'
import type { UpdateUiState } from '../../shared/update-api'
import { useI18n } from './locale'

function formatMb(bytes: number): string {
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
}

/**
 * Floating auto-update notification card rendered in the shell React layer.
 * Receives live state over IPC (`update:state-changed`) when a new release is
 * found, while downloading with progress, and once ready to install.
 */
export function UpdateToast() {
  const { t } = useI18n()
  const [state, setState] = useState<UpdateUiState | null>(null)
  const [dismissedKey, setDismissedKey] = useState<string | null>(null)
  const [installing, setInstalling] = useState(false)

  useEffect(() => {
    let alive = true
    void window.aiOffice
      .getUpdateState?.()
      .then((s) => {
        if (alive && s) setState(s)
      })
      .catch(() => undefined)
    const off = window.aiOffice.onUpdateStateChanged?.((next) => {
      setState(next)
    })
    return () => {
      alive = false
      off?.()
    }
  }, [])

  if (!state) return null
  if (state.phase === 'checking' || state.phase === 'up-to-date') return null

  const stateKey = `${state.phase}:${state.version}`
  // Re-open automatically when a download finishes even if the user hid the progress card
  const isDismissed =
    dismissedKey === stateKey ||
    (state.phase === 'downloading' && dismissedKey === `available:${state.version}`)
  if (isDismissed) return null

  const pct = Math.max(0, Math.min(100, Math.round(state.percent)))
  const hasTransferStats =
    typeof state.transferred === 'number' && typeof state.total === 'number' && state.total > 0

  let title = t('setUpdateFoundTitle', { version: state.version })
  if (state.phase === 'downloading') {
    title = t('setUpdateDownloadingTitle', { version: state.version })
  } else if (state.phase === 'verifying') {
    title = state.strings.verifying || 'Verifying update signature…'
  } else if (state.phase === 'downloaded') {
    title = t('setUpdateReadyTitle', { version: state.version })
  } else if (state.phase === 'error' || state.phase === 'manual') {
    title = t('setUpdateErrorTitle')
  }

  return (
    <aside className="upd-toast" role="status" aria-live="polite">
      <div className="upd-toast-head">
        <span className={`upd-toast-badge upd-toast-badge-${state.phase}`} aria-hidden="true">
          {state.phase === 'downloaded' ? (
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
              <path
                d="m3.5 8.5 3 3 6-7"
                stroke="currentColor"
                strokeWidth="1.8"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          ) : state.phase === 'error' || state.phase === 'manual' ? (
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
              <path
                d="M8 4.5v4M8 11.2h.01"
                stroke="currentColor"
                strokeWidth="1.8"
                strokeLinecap="round"
              />
            </svg>
          ) : (
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
              <path
                d="M8 2.5v7.5m0 0 3-3m-3 3-3-3M3 13h10"
                stroke="currentColor"
                strokeWidth="1.6"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          )}
        </span>
        <div className="upd-toast-titles">
          <div className="upd-toast-title">{title}</div>
          <div className="upd-toast-sub">
            v{state.currentVersion} → v{state.version}
          </div>
        </div>
        <button
          type="button"
          className="upd-toast-close"
          aria-label={t('setUpdateLater')}
          onClick={() => setDismissedKey(stateKey)}
        >
          ×
        </button>
      </div>

      {(state.phase === 'downloading' || state.phase === 'verifying') && (
        <div className="upd-toast-progress">
          <div className="upd-toast-track">
            <div className="upd-toast-bar" style={{ width: `${state.phase === 'verifying' ? 100 : pct}%` }} />
          </div>
          <div className="upd-toast-meta">
            <span>
              {state.phase === 'verifying'
                ? state.strings.verifying || 'Verifying update signature…'
                : hasTransferStats
                  ? `${formatMb(state.transferred!)} / ${formatMb(state.total!)}`
                  : t('setUpdateDownloading', { percent: pct })}
            </span>
            <span>{state.phase === 'verifying' ? '100%' : `${pct}%`}</span>
          </div>
        </div>
      )}

      {(state.phase === 'error' || state.phase === 'manual') && (
        <div className="upd-toast-desc">
          {state.phase === 'manual'
            ? state.error || state.strings.manualDesc
            : state.error || state.strings.failed || t('setUpdateCheckFailed')}
        </div>
      )}

      <div className="upd-toast-actions">
        {state.phase === 'available' && (
          <button
            type="button"
            className="upd-toast-btn upd-toast-btn-primary"
            onClick={() => void window.aiOffice.downloadUpdate?.()}
          >
            {t('setUpdateDownloadNow')}
          </button>
        )}
        {(state.phase === 'downloaded' || state.phase === 'verifying') && (
          <button
            type="button"
            className="upd-toast-btn upd-toast-btn-primary"
            disabled={installing || state.phase === 'verifying'}
            onClick={() => {
              if (installing || state.phase !== 'downloaded') return
              setInstalling(true)
              void Promise.resolve(window.aiOffice.installUpdate?.())
                .catch(() => {})
                .finally(() => setInstalling(false))
            }}
          >
            {t('setUpdateRestart')}
          </button>
        )}
        {state.phase === 'error' && (
          <button
            type="button"
            className="upd-toast-btn upd-toast-btn-primary"
            onClick={() => void window.aiOffice.downloadUpdate?.()}
          >
            {t('setUpdateRetry')}
          </button>
        )}
        {state.phase === 'manual' && (
          <button
            type="button"
            className="upd-toast-btn upd-toast-btn-primary"
            onClick={() => void window.aiOffice.openDownloadPage?.()}
          >
            {t('setUpdateOpenReleases')}
          </button>
        )}
        <button type="button" className="upd-toast-btn" onClick={() => setDismissedKey(stateKey)}>
          {t('setUpdateLater')}
        </button>
      </div>
    </aside>
  )
}
