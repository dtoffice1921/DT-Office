import { execFile } from 'node:child_process'
import { existsSync } from 'node:fs'
import { utimes } from 'node:fs/promises'
import { homedir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { app, nativeImage, shell } from 'electron'
import { readAppSettings, writeAppSetting } from './app-settings'
import { isEphemeralInstall } from './cli-link'
import { macAppBundlePath } from './default-app'

export const MAC_BUNDLE_ID = 'com.genoffice.app'
export const LSREGISTER_PATH =
  '/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister'
const SETTING_KEY = 'macInstallState'

export interface MacInstallRecord {
  version: string
  bundlePath: string
}

export interface MacBundleMeta {
  bundleId: string | null
  version: string | null
}

export interface MacInstallMaintenanceDeps {
  platform: NodeJS.Platform
  packaged: boolean
  exePath: string
  resourcesPath: string
  version: string
  argv: readonly string[]
  env: NodeJS.ProcessEnv
  homeDir: string
  settingsPath: string
  existsSync: (path: string) => boolean
  touchPath: (path: string) => Promise<void>
  run: (cmd: string, args: string[]) => Promise<string>
  trashItem: (path: string) => Promise<void>
  setDockIcon?: (iconPath: string) => void
  readSettings?: (path: string) => Record<string, unknown>
  writeSetting?: (path: string, key: string, value: unknown) => void
  readBundleMeta?: (bundlePath: string) => Promise<MacBundleMeta | null>
}

export interface MacInstallMaintenanceResult {
  refreshed: boolean
  removedDuplicates: string[]
}

function defaultExecFile(cmd: string, args: string[]): Promise<string> {
  return new Promise((resolvePromise, rejectPromise) => {
    execFile(cmd, args, { timeout: 10_000 }, (err, stdout) => {
      if (err) rejectPromise(err)
      else resolvePromise(String(stdout))
    })
  })
}

async function defaultTouchPath(targetPath: string): Promise<void> {
  const now = new Date()
  await utimes(targetPath, now, now)
}

export async function readMacBundleMeta(
  bundlePath: string,
  run: (cmd: string, args: string[]) => Promise<string> = defaultExecFile,
): Promise<MacBundleMeta | null> {
  const plistPath = join(bundlePath, 'Contents', 'Info.plist')
  try {
    const raw = await run('plutil', ['-convert', 'json', '-o', '-', plistPath])
    const parsed = JSON.parse(raw) as Record<string, unknown>
    return {
      bundleId: typeof parsed.CFBundleIdentifier === 'string' ? parsed.CFBundleIdentifier : null,
      version:
        typeof parsed.CFBundleShortVersionString === 'string'
          ? parsed.CFBundleShortVersionString
          : typeof parsed.CFBundleVersion === 'string'
            ? parsed.CFBundleVersion
            : null,
    }
  } catch {
    return null
  }
}

/** True only when the app bundle resides directly inside /Applications or ~/Applications. */
export function isManagedApplicationsInstall(bundlePath: string, homeDir: string): boolean {
  const parent = resolve(dirname(bundlePath))
  return parent === '/Applications' || parent === resolve(homeDir, 'Applications')
}

function parseVersionParts(version: string): number[] | null {
  const core = version.trim().split('-')[0]?.split('+')[0] ?? ''
  if (!core) return null
  const parts = core.split('.')
  if (!parts.every((p) => /^\d+$/.test(p))) return null
  return parts.map(Number)
}

/** True when candidateVersion is strictly newer than currentVersion (keep newer side-by-side). */
function isStrictlyNewerVersion(candidateVersion: string | null, currentVersion: string): boolean {
  if (!candidateVersion) return false
  const a = parseVersionParts(candidateVersion)
  const b = parseVersionParts(currentVersion)
  if (!a || !b) return false
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    const x = a[i] ?? 0
    const y = b[i] ?? 0
    if (x !== y) return x > y
  }
  return false
}

function readStoredRecord(
  readSettings: (path: string) => Record<string, unknown>,
  settingsPath: string,
): MacInstallRecord | null {
  const raw = readSettings(settingsPath)[SETTING_KEY]
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null
  const obj = raw as Record<string, unknown>
  if (typeof obj.version === 'string' && typeof obj.bundlePath === 'string') {
    return { version: obj.version, bundlePath: obj.bundlePath }
  }
  return null
}

/**
 * Keep macOS LaunchServices / IconServices aligned after an in-place update or
 * DMG replacement, and clear duplicate DTOffice / legacy DTOffice bundles in
 * /Applications or ~/Applications without touching user data or unrelated apps.
 */
export async function maintainMacInstall(
  deps: MacInstallMaintenanceDeps,
): Promise<MacInstallMaintenanceResult> {
  const result: MacInstallMaintenanceResult = { refreshed: false, removedDuplicates: [] }
  if (!deps.packaged || deps.platform !== 'darwin') return result
  if (isEphemeralInstall(deps.resourcesPath, deps.env)) return result

  const bundlePath = macAppBundlePath(deps.exePath)
  if (!bundlePath) return result
  const resolvedBundlePath = resolve(bundlePath)

  const readSettings = deps.readSettings ?? readAppSettings
  const writeSetting = deps.writeSetting ?? writeAppSetting
  const readMeta = deps.readBundleMeta ?? ((p) => readMacBundleMeta(p, deps.run))

  const prev = readStoredRecord(readSettings, deps.settingsPath)
  const isUpdatedLaunch = deps.argv.includes('--updated')
  const needsRefresh =
    isUpdatedLaunch ||
    prev === null ||
    prev.version !== deps.version ||
    resolve(prev.bundlePath) !== resolvedBundlePath

  if (needsRefresh) {
    try {
      await deps.touchPath(resolvedBundlePath)
    } catch {
      // ignore if directory timestamp cannot be updated (e.g. root-owned /Applications install)
    }
    try {
      await deps.run(LSREGISTER_PATH, ['-f', resolvedBundlePath])
    } catch {
      // best-effort LaunchServices refresh
    }
    const iconPng = join(deps.resourcesPath, 'icon.png')
    if (deps.existsSync(iconPng)) {
      try {
        deps.setDockIcon?.(iconPng)
      } catch {
        // ignore if Dock icon update is unavailable
      }
    }
    try {
      writeSetting(deps.settingsPath, SETTING_KEY, {
        version: deps.version,
        bundlePath: resolvedBundlePath,
      } satisfies MacInstallRecord)
    } catch {
      // best-effort settings persistence
    }
    result.refreshed = true
  }

  if (!isManagedApplicationsInstall(resolvedBundlePath, deps.homeDir)) {
    return result
  }

  const appRoots = ['/Applications', resolve(deps.homeDir, 'Applications')]
  const currentName = basename(resolvedBundlePath)
  const candidates: Array<{ path: string; legacyName: boolean }> = []
  for (const root of appRoots) {
    candidates.push({ path: resolve(root, 'GenOffice.app'), legacyName: true })
    candidates.push({ path: resolve(root, 'DT Office.app'), legacyName: false })
    if (currentName !== 'DTOffice.app') {
      candidates.push({ path: resolve(root, 'DTOffice.app'), legacyName: false })
    } else {
      const sibling = resolve(root, 'DTOffice.app')
      if (sibling !== resolvedBundlePath) candidates.push({ path: sibling, legacyName: false })
    }
  }

  for (const candidate of candidates) {
    if (candidate.path === resolvedBundlePath || !deps.existsSync(candidate.path)) continue
    const meta = await readMeta(candidate.path)
    if (!meta || meta.bundleId !== MAC_BUNDLE_ID) continue
    if (!candidate.legacyName && isStrictlyNewerVersion(meta.version, deps.version)) continue

    try {
      await deps.run(LSREGISTER_PATH, ['-u', candidate.path])
    } catch {
      // unregister is best-effort
    }
    try {
      await deps.trashItem(candidate.path)
      result.removedDuplicates.push(candidate.path)
    } catch {
      // ignore permission errors on admin-owned bundles
    }
  }

  return result
}

export async function maintainMacInstallBestEffort(settingsPath: string): Promise<void> {
  if (!app.isPackaged || process.platform !== 'darwin') return
  try {
    await maintainMacInstall({
      platform: process.platform,
      packaged: app.isPackaged,
      exePath: app.getPath('exe'),
      resourcesPath: process.resourcesPath,
      version: app.getVersion(),
      argv: process.argv,
      env: process.env,
      homeDir: homedir(),
      settingsPath,
      existsSync,
      touchPath: defaultTouchPath,
      run: defaultExecFile,
      trashItem: (targetPath) => shell.trashItem(targetPath),
      setDockIcon: (iconPath) => {
        const img = nativeImage.createFromPath(iconPath)
        if (!img.isEmpty()) app.dock?.setIcon(img)
      },
    })
  } catch (err) {
    console.warn(
      '[mac-install] maintenance failed:',
      err instanceof Error ? err.message : String(err),
    )
  }
}
