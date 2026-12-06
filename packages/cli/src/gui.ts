import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { realizedPath } from './fs'
import { CliError, EXIT } from './result'

export const PRODUCT_NAME = 'DTOffice'
export const LEGACY_STORAGE_NAME = 'DT Office'

const PACKAGED_PROFILES = [PRODUCT_NAME, LEGACY_STORAGE_NAME, 'GenOffice', 'AI Office']
const DEV_PROFILES = ['DTOffice-Dev', 'GenOffice-Dev', 'GenOffice Dev', 'DT Office-Dev']

/** Prefer the first existing profile without copying partially open databases or DPAPI state. */
export function selectUserDataDir(base: string, packaged: boolean): string {
  const dirs = (packaged ? PACKAGED_PROFILES : DEV_PROFILES).map((name) => join(base, name))
  for (const dir of dirs) {
    try {
      if (readdirSync(dir).length) return dir
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code
      if (code !== 'ENOENT' && code !== 'ENOTDIR') throw error
    }
  }
  return dirs[0]!
}

function appDataDir(env: NodeJS.ProcessEnv): string {
  const home = env.HOME || homedir()
  if (process.platform === 'darwin') return join(home, 'Library', 'Application Support')
  if (process.platform === 'win32') return env.APPDATA || join(home, 'AppData', 'Roaming')
  return env.XDG_CONFIG_HOME || join(home, '.config')
}

export function dtofficeUserDataDir(env: NodeJS.ProcessEnv): string {
  return (
    (env.DTOFFICE_USER_DATA ?? env.GENOFFICE_USER_DATA) || selectUserDataDir(appDataDir(env), true)
  )
}

/** Scan current and prior data roots for live registries and control sockets. */
export function dtofficeUserDataDirs(env: NodeJS.ProcessEnv): string[] {
  const override = env.DTOFFICE_USER_DATA ?? env.GENOFFICE_USER_DATA
  if (override) return [override]
  return [...PACKAGED_PROFILES, ...DEV_PROFILES].map((name) => join(appDataDir(env), name))
}

export interface GuiOpenDocuments {
  pid: number
  paths: string[]
}

/**
 * Files the running DTOffice shell has open, from the registries it publishes
 * on every tab change (apps/shell/src/main/open-documents.ts). Empty when no
 * shell is running: a registry whose pid is gone is a crash leftover.
 */
export function guiOpenDocuments(
  env: NodeJS.ProcessEnv,
  dirs = dtofficeUserDataDirs(env),
): GuiOpenDocuments[] {
  const live: GuiOpenDocuments[] = []
  for (const dir of dirs) {
    const path = join(dir, 'open-documents.json')
    if (!existsSync(path)) continue
    try {
      const raw = JSON.parse(readFileSync(path, 'utf8')) as Partial<GuiOpenDocuments>
      if (typeof raw.pid !== 'number' || !Array.isArray(raw.paths)) continue
      if (!processAlive(raw.pid)) continue
      live.push({
        pid: raw.pid,
        paths: raw.paths.filter((p): p is string => typeof p === 'string'),
      })
    } catch {
      continue
    }
  }
  return live
}

function processAlive(pid: number): boolean {
  try {
    process.kill(pid, 0)
    return true
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'EPERM'
  }
}

/** Refuses to write a document the editor is showing; `--force` skips this. */
export function assertNotOpenInGui(abs: string, env: NodeJS.ProcessEnv): void {
  const target = realizedPath(abs)
  for (const open of guiOpenDocuments(env)) {
    if (!open.paths.some((p) => realizedPath(p) === target)) continue
    throw new CliError(
      EXIT.file,
      `DTOffice has this file open: ${abs}`,
      { gui_pid: open.pid },
      {
        reason: 'file_open_in_gui',
        suggestion:
          'close the tab in DTOffice first, or pass --force to write anyway (the editor may overwrite your change on its next save)',
      },
    )
  }
}
