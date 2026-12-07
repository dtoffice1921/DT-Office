import type { BrowserWindow } from 'electron'
import { autoUpdater } from 'electron-updater'

/**
 * Standalone Docs auto-updater is intentionally disabled (fail-closed):
 * standalone builds lack detached Ed25519 signature verification, and all
 * desktop releases ship via `@dtoffice/shell` which owns the signed updater.
 */
let started = false

export function initDocsAutoUpdater(_getWindow: () => BrowserWindow | null): void {
  if (started) return
  started = true
  autoUpdater.autoDownload = false
  autoUpdater.autoInstallOnAppQuit = false
}
