// Contract between the update window renderer (update.html) and the shell
// main process. Update-dialog IPC surface:
// get-state / download / install / later + a state-changed push event.

export const UPDATE_CHANNELS = {
  getState: 'update:get-state',
  checkNow: 'update:check-now',
  download: 'update:download',
  install: 'update:install',
  later: 'update:later',
  openDownload: 'update:open-download',
  changed: 'update:changed',
  /** pushed to the shell window so Settings → About and the React toast can show update status */
  stateChanged: 'update:state-changed',
  /** Settings → About "update to vX": re-open the (minimized) dialog and act */
  openForUpdate: 'update:open-for-update',
} as const

/** 'manual' = automatic updating is not working for this version (repeated
 * failures, e.g. a signing-identity change the installed app refuses) — the
 * dialog guides the user to download the installer from the releases page */
export type UpdatePhase =
  | 'checking'
  | 'available'
  | 'downloading'
  | 'verifying'
  | 'downloaded'
  | 'up-to-date'
  | 'error'
  | 'manual'

export type UpdateCheckOutcome =
  | 'checking'
  | 'available'
  | 'downloaded'
  | 'up-to-date'
  | 'error'
  | 'unsupported'
  | 'busy'

export interface UpdateCheckResult {
  outcome: UpdateCheckOutcome
  version?: string
  currentVersion: string
  error?: string
}

/** window copy is localized in the main process (owner of UI language) */
export interface UpdateUiStrings {
  title: string
  headline: string
  desc: string
  download: string
  later: string
  install: string
  downloading: string
  verifying?: string
  failed: string
  retry: string
  manualDesc: string
  openDownload: string
}

export interface UpdateUiState {
  phase: UpdatePhase
  version: string
  currentVersion: string
  /** 0-100, meaningful while downloading */
  percent: number
  /** optional download metrics for the React progress notification */
  bytesPerSecond?: number
  transferred?: number
  total?: number
  /** optional error summary when phase === 'error' */
  error?: string
  /** BCP-47 tag for documentElement.lang (drives CJK font selection) */
  lang: string
  strings: UpdateUiStrings
}

/** Settings → About reads the update state, triggers manual checks, and acts on updates */
export interface UpdateSettingsApi {
  getUpdateState(): Promise<UpdateUiState | null>
  onUpdateStateChanged(handler: (state: UpdateUiState | null) => void): () => void
  /** re-open the update dialog; a download that has not started also starts */
  openUpdateDialog(): Promise<boolean>
  /** manually check for updates from Settings → About */
  checkForUpdates(): Promise<UpdateCheckResult>
  /** start or retry downloading the available update */
  downloadUpdate(): Promise<void>
  /** quit and install the downloaded update */
  installUpdate(): Promise<void>
  /** open the GitHub Releases download page */
  openDownloadPage(): Promise<void>
}

export interface UpdateWindowApi {
  getState(): Promise<UpdateUiState | null>
  download(): void
  install(): void
  later(): void
  openDownload(): void
  onState(handler: (state: UpdateUiState) => void): () => void
}

/** user-selectable update channel; 'stable' maps to the latest.yml feed, 'beta' to beta.yml */
export type UpdateChannel = 'stable' | 'beta'

export function isUpdateChannel(v: unknown): v is UpdateChannel {
  return v === 'stable' || v === 'beta'
}
