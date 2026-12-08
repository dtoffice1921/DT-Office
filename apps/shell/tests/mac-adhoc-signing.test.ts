import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { resolve } from 'node:path'
import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'

const shellRoot = resolve(import.meta.dirname, '..')
const builderSource = readFileSync(resolve(shellRoot, 'electron-builder.cjs'), 'utf8')
const shellRequire = createRequire(resolve(shellRoot, 'electron-builder.cjs'))

interface MacSigningConfig {
  identity?: string | null
  hardenedRuntime?: boolean
  timestamp?: string
  notarize?: boolean
  gatekeeperAssess?: boolean
  entitlements?: string
  entitlementsInherit?: string
}

/** Evaluate electron-builder.cjs in an isolated VM with synthetic macOS env vars. */
function loadMacConfig(env: Record<string, string | undefined>): MacSigningConfig {
  const mod = { exports: {} as { mac?: MacSigningConfig } }
  runInNewContext(builderSource, {
    module: mod,
    exports: mod.exports,
    __dirname: shellRoot,
    process: {
      platform: 'darwin',
      arch: 'arm64',
      env: { ...env },
      execPath: '/usr/bin/node',
    },
    require: (id: string) => {
      if (id === 'electron/package.json') return { version: '43.8.3' }
      return shellRequire(id)
    },
  })
  return mod.exports.mac ?? {}
}

describe('macOS ad-hoc vs Developer ID signing config', () => {
  it('uses bottom-up ad-hoc signing with hardenedRuntime disabled when no Developer ID env vars are present', () => {
    const mac = loadMacConfig({})
    expect(mac.identity).toBe('-')
    expect(mac.hardenedRuntime).toBe(false)
    expect(mac.timestamp).toBe('none')
    expect(mac.notarize).toBe(false)
    expect(mac.gatekeeperAssess).toBe(false)
    expect(mac.entitlements).toBe('build/entitlements.mac.plist')
    expect(mac.entitlementsInherit).toBe('build/entitlements.mac.plist')
  })

  it.each([
    ['CSC_LINK', { CSC_LINK: 'file:///tmp/dev-id.p12' }],
    ['CSC_NAME', { CSC_NAME: 'Developer ID Application: Example' }],
    ['APPLE_KEYCHAIN_PROFILE', { APPLE_KEYCHAIN_PROFILE: 'dtoffice-notary' }],
    [
      'APPLE_ID + APPLE_APP_SPECIFIC_PASSWORD + APPLE_TEAM_ID',
      {
        APPLE_ID: 'dev@example.com',
        APPLE_APP_SPECIFIC_PASSWORD: 'app-password',
        APPLE_TEAM_ID: 'TEAM123456',
      },
    ],
    ['DTOFFICE_REQUIRE_APP_CODESIGN=1', { DTOFFICE_REQUIRE_APP_CODESIGN: '1' }],
  ])('keeps Developer ID signing, hardenedRuntime, and notarization when %s is set', (_label, env) => {
    const mac = loadMacConfig(env)
    expect(mac.identity).toBeUndefined()
    expect(mac.hardenedRuntime).toBe(true)
    expect(mac.timestamp).toBeUndefined()
    expect(mac.notarize).toBe(true)
  })

  it('requires all three Apple ID credentials before enabling Developer ID mode', () => {
    const mac = loadMacConfig({ APPLE_ID: 'dev@example.com', APPLE_TEAM_ID: 'TEAM123456' })
    expect(mac.identity).toBe('-')
    expect(mac.hardenedRuntime).toBe(false)
    expect(mac.notarize).toBe(false)
  })

  it('falls back to ad-hoc signing when CSC_IDENTITY_AUTO_DISCOVERY is false even if CSC_LINK is present', () => {
    const mac = loadMacConfig({
      CSC_IDENTITY_AUTO_DISCOVERY: 'false',
      CSC_LINK: 'file:///tmp/dev-id.p12',
    })
    expect(mac.identity).toBe('-')
    expect(mac.hardenedRuntime).toBe(false)
    expect(mac.timestamp).toBe('none')
    expect(mac.notarize).toBe(false)
  })
})
