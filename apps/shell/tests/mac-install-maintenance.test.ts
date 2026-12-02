import { resolve } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import {
  LSREGISTER_PATH,
  MAC_BUNDLE_ID,
  isManagedApplicationsInstall,
  maintainMacInstall,
  type MacBundleMeta,
  type MacInstallMaintenanceDeps,
} from '../src/main/mac-install-maintenance'

function makeDeps(
  overrides: Partial<MacInstallMaintenanceDeps> = {},
  files: Set<string> = new Set(),
  metas: Record<string, MacBundleMeta | null> = {},
): {
  deps: MacInstallMaintenanceDeps
  settings: Record<string, unknown>
  touched: string[]
  ran: Array<{ cmd: string; args: string[] }>
  trashed: string[]
  dockIcons: string[]
} {
  const settings: Record<string, unknown> = {}
  const touched: string[] = []
  const ran: Array<{ cmd: string; args: string[] }> = []
  const trashed: string[] = []
  const dockIcons: string[] = []

  const deps: MacInstallMaintenanceDeps = {
    platform: 'darwin',
    packaged: true,
    exePath: '/Applications/DT Office.app/Contents/MacOS/DT Office',
    resourcesPath: '/Applications/DT Office.app/Contents/Resources',
    version: '1.0.0',
    argv: [],
    env: {},
    homeDir: '/Users/tester',
    settingsPath: '/tmp/app-settings.json',
    existsSync: (p) => files.has(resolve(p)) || files.has(p),
    touchPath: async (p) => {
      touched.push(p)
    },
    run: async (cmd, args) => {
      ran.push({ cmd, args })
      return ''
    },
    trashItem: async (p) => {
      trashed.push(p)
    },
    setDockIcon: (iconPath) => {
      dockIcons.push(iconPath)
    },
    readSettings: () => settings,
    writeSetting: (_path, key, value) => {
      settings[key] = value
    },
    readBundleMeta: async (bundlePath) => metas[resolve(bundlePath)] ?? null,
    ...overrides,
  }
  return { deps, settings, touched, ran, trashed, dockIcons }
}

describe('isManagedApplicationsInstall', () => {
  it('accepts /Applications and ~/Applications only', () => {
    expect(isManagedApplicationsInstall('/Applications/DT Office.app', '/Users/alice')).toBe(true)
    expect(
      isManagedApplicationsInstall('/Users/alice/Applications/DT Office.app', '/Users/alice'),
    ).toBe(true)
    expect(
      isManagedApplicationsInstall('/Users/alice/Downloads/DT Office.app', '/Users/alice'),
    ).toBe(false)
    expect(isManagedApplicationsInstall('/Volumes/DT Office/DT Office.app', '/Users/alice')).toBe(
      false,
    )
  })
})

describe('maintainMacInstall', () => {
  it('skips dev and non-macOS runs and ephemeral DMG launches', async () => {
    const dev = makeDeps({ packaged: false })
    expect(await maintainMacInstall(dev.deps)).toEqual({ refreshed: false, removedDuplicates: [] })

    const win = makeDeps({ platform: 'win32' })
    expect(await maintainMacInstall(win.deps)).toEqual({ refreshed: false, removedDuplicates: [] })

    const dmg = makeDeps({
      exePath: '/Volumes/DT Office/DT Office.app/Contents/MacOS/DT Office',
      resourcesPath: '/Volumes/DT Office/DT Office.app/Contents/Resources',
    })
    expect(await maintainMacInstall(dmg.deps)).toEqual({ refreshed: false, removedDuplicates: [] })
    expect(dmg.ran).toEqual([])
  })

  it('refreshes LaunchServices, bundle mtime, and Dock icon when version changes', async () => {
    const files = new Set(['/Applications/DT Office.app/Contents/Resources/icon.png'])
    const { deps, settings, touched, ran, dockIcons } = makeDeps({}, files)
    settings.macInstallState = { version: '0.12.0', bundlePath: '/Applications/DT Office.app' }

    const res = await maintainMacInstall(deps)
    expect(res.refreshed).toBe(true)
    expect(touched).toEqual(['/Applications/DT Office.app'])
    expect(ran).toEqual([{ cmd: LSREGISTER_PATH, args: ['-f', '/Applications/DT Office.app'] }])
    expect(dockIcons).toEqual(['/Applications/DT Office.app/Contents/Resources/icon.png'])
    expect(settings.macInstallState).toEqual({
      version: '1.0.0',
      bundlePath: '/Applications/DT Office.app',
    })
  })

  it('does not re-register LaunchServices when already refreshed on the same version and path', async () => {
    const { deps, settings, touched, ran } = makeDeps()
    settings.macInstallState = { version: '1.0.0', bundlePath: '/Applications/DT Office.app' }

    const res = await maintainMacInstall(deps)
    expect(res.refreshed).toBe(false)
    expect(touched).toEqual([])
    expect(ran).toEqual([])
  })

  it('removes legacy GenOffice.app and older duplicate DT Office.app only when bundleId matches', async () => {
    const legacySystem = '/Applications/GenOffice.app'
    const dupUser = '/Users/tester/Applications/DT Office.app'
    const unrelatedApp = '/Applications/OtherOffice.app'
    const files = new Set([legacySystem, dupUser, unrelatedApp])
    const metas: Record<string, MacBundleMeta | null> = {
      [legacySystem]: { bundleId: MAC_BUNDLE_ID, version: '0.9.0' },
      [dupUser]: { bundleId: MAC_BUNDLE_ID, version: '0.12.0' },
      [unrelatedApp]: { bundleId: 'com.example.other', version: '1.0.0' },
    }
    const { deps, ran, trashed } = makeDeps({}, files, metas)

    const res = await maintainMacInstall(deps)
    expect(res.removedDuplicates).toEqual([legacySystem, dupUser])
    expect(trashed).toEqual([legacySystem, dupUser])
    expect(ran).toContainEqual({ cmd: LSREGISTER_PATH, args: ['-u', legacySystem] })
    expect(ran).toContainEqual({ cmd: LSREGISTER_PATH, args: ['-u', dupUser] })
  })

  it('never trashes a bundle whose CFBundleIdentifier differs or is strictly newer', async () => {
    const spoofLegacy = '/Applications/GenOffice.app'
    const newerSibling = '/Users/tester/Applications/DT Office.app'
    const files = new Set([spoofLegacy, newerSibling])
    const metas: Record<string, MacBundleMeta | null> = {
      [spoofLegacy]: { bundleId: 'com.other.vendor', version: '1.0.0' },
      [newerSibling]: { bundleId: MAC_BUNDLE_ID, version: '2.0.0' },
    }
    const { deps, trashed } = makeDeps({ version: '1.0.0' }, files, metas)

    const res = await maintainMacInstall(deps)
    expect(res.removedDuplicates).toEqual([])
    expect(trashed).toEqual([])
  })

  it('never scans duplicates when running outside /Applications or ~/Applications', async () => {
    const files = new Set(['/Applications/GenOffice.app'])
    const metas = { '/Applications/GenOffice.app': { bundleId: MAC_BUNDLE_ID, version: '0.9.0' } }
    const { deps, trashed } = makeDeps(
      {
        exePath: '/Users/tester/Downloads/DT Office.app/Contents/MacOS/DT Office',
        resourcesPath: '/Users/tester/Downloads/DT Office.app/Contents/Resources',
        argv: ['--updated'],
      },
      files,
      metas,
    )

    const res = await maintainMacInstall(deps)
    expect(res.refreshed).toBe(true)
    expect(res.removedDuplicates).toEqual([])
    expect(trashed).toEqual([])
  })
})
