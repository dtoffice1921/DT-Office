import { createHash } from 'node:crypto'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { UpdateInfo } from 'electron-updater'
import {
  isSquirrelSignatureError,
  prepareAndInstallMacZipUpdate,
  resolveDownloadedUpdateFile,
  verifyFileSha512,
  type MacZipUpdateDeps,
} from '../src/main/mac-zip-updater'

const tempDirs: string[] = []

afterEach(() => {
  while (tempDirs.length > 0) {
    const dir = tempDirs.pop()!
    rmSync(dir, { recursive: true, force: true })
  }
})

function makeBaseDeps(overrides: Partial<MacZipUpdateDeps> = {}): MacZipUpdateDeps {
  return {
    platform: 'darwin',
    packaged: true,
    pid: 4242,
    exePath: '/Applications/DT Office.app/Contents/MacOS/DT Office',
    resourcesPath: '/Applications/DT Office.app/Contents/Resources',
    env: {},
    zipPath: '/tmp/DT-Office-1.0.1-arm64-mac.zip',
    expectedSha512: 'abc123==',
    expectedVersion: '1.0.1',
    existsSync: () => true,
    canWritePath: async () => true,
    verifySha512: async () => true,
    run: async (cmd) => {
      if (cmd === 'plutil') {
        return JSON.stringify({
          CFBundleIdentifier: 'com.genoffice.app',
          CFBundleShortVersionString: '1.0.1',
          CFBundleExecutable: 'DT Office',
        })
      }
      return ''
    },
    readDir: () => ['DT Office.app'],
    makeTempDir: () => '/tmp/dtoffice-stage',
    removeDir: vi.fn(),
    spawnDetachedSwap: vi.fn(),
    ...overrides,
  }
}

describe('mac-zip-updater', () => {
  it('recognizes Squirrel.Mac signature validation errors', () => {
    expect(isSquirrelSignatureError('Could not get code signature for running application')).toBe(
      true,
    )
    expect(
      isSquirrelSignatureError('Code signature at URL file:///... did not pass validation'),
    ).toBe(true)
    expect(isSquirrelSignatureError('Team ID changed')).toBe(true)
    expect(isSquirrelSignatureError('ERR_CONNECTION_TIMED_OUT')).toBe(false)
  })

  it('resolves downloadedFile path and matching sha512 from UpdateInfo', () => {
    const info = {
      version: '1.0.1',
      downloadedFile:
        '/Users/test/Library/Caches/@genofficeshell-updater/pending/DT-Office-1.0.1-arm64-mac.zip',
      files: [
        { url: 'DT-Office-1.0.1-arm64.dmg', sha512: 'dmgSha' },
        { url: 'DT-Office-1.0.1-arm64-mac.zip', sha512: 'zipSha' },
      ],
    } as unknown as UpdateInfo
    expect(resolveDownloadedUpdateFile(info)).toEqual({
      filePath:
        '/Users/test/Library/Caches/@genofficeshell-updater/pending/DT-Office-1.0.1-arm64-mac.zip',
      expectedSha512: 'zipSha',
    })
  })

  it('verifies real file sha512 digests accurately', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'mac-zip-sha-'))
    tempDirs.push(dir)
    const filePath = join(dir, 'update.zip')
    const payload = Buffer.from('verified-update-archive-bytes')
    writeFileSync(filePath, payload)
    const expected = createHash('sha512').update(payload).digest('base64')

    expect(await verifyFileSha512(filePath, expected)).toBe(true)
    expect(await verifyFileSha512(filePath, 'wrong-digest')).toBe(false)
  })

  it('refuses ephemeral /Applications DMG mounts cleanly', async () => {
    const spawnDetachedSwap = vi.fn()
    const outcome = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        exePath: '/Volumes/DT Office/DT Office.app/Contents/MacOS/DT Office',
        resourcesPath: '/Volumes/DT Office/DT Office.app/Contents/Resources',
        spawnDetachedSwap,
      }),
    )
    expect(outcome.ok).toBe(false)
    expect(outcome.reason).toBe('not-writable')
    expect(spawnDetachedSwap).not.toHaveBeenCalled()
  })

  it('surfaces not-writable when target folder cannot be written', async () => {
    const spawnDetachedSwap = vi.fn()
    const outcome = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        canWritePath: async () => false,
        spawnDetachedSwap,
      }),
    )
    expect(outcome.ok).toBe(false)
    expect(outcome.reason).toBe('not-writable')
    expect(outcome.error).toContain('write permission')
    expect(spawnDetachedSwap).not.toHaveBeenCalled()
  })

  it('rejects archive that fails sha512 verification without extracting', async () => {
    const run = vi.fn(async () => '')
    const spawnDetachedSwap = vi.fn()
    const outcome = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        verifySha512: async () => false,
        run,
        spawnDetachedSwap,
      }),
    )
    expect(outcome.ok).toBe(false)
    expect(outcome.reason).toBe('integrity-failed')
    expect(run).not.toHaveBeenCalled()
    expect(spawnDetachedSwap).not.toHaveBeenCalled()
  })

  it('rejects staged bundle with mismatched CFBundleIdentifier and cleans staging dir', async () => {
    const removeDir = vi.fn()
    const spawnDetachedSwap = vi.fn()
    const outcome = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        run: async (cmd) => {
          if (cmd === 'plutil') {
            return JSON.stringify({
              CFBundleIdentifier: 'com.evil.spoof',
              CFBundleShortVersionString: '1.0.1',
              CFBundleExecutable: 'DT Office',
            })
          }
          return ''
        },
        removeDir,
        spawnDetachedSwap,
      }),
    )
    expect(outcome.ok).toBe(false)
    expect(outcome.reason).toBe('failed')
    expect(outcome.error).toContain('bundle identifier')
    expect(removeDir).toHaveBeenCalledWith('/tmp/dtoffice-stage')
    expect(spawnDetachedSwap).not.toHaveBeenCalled()
  })

  it('extracts with ditto, verifies metadata, clears quarantine, and spawns in-place swap', async () => {
    const run = vi.fn(async (cmd: string) => {
      if (cmd === 'plutil') {
        return JSON.stringify({
          CFBundleIdentifier: 'com.genoffice.app',
          CFBundleShortVersionString: '1.0.1',
          CFBundleExecutable: 'DT Office',
        })
      }
      return ''
    })
    const spawnDetachedSwap = vi.fn()
    const outcome = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        run,
        spawnDetachedSwap,
      }),
    )
    expect(outcome).toEqual({ ok: true })
    expect(run).toHaveBeenCalledWith('/usr/bin/ditto', [
      '-xk',
      '/tmp/DT-Office-1.0.1-arm64-mac.zip',
      '/tmp/dtoffice-stage',
    ])
    expect(run).toHaveBeenCalledWith('xattr', [
      '-dr',
      'com.apple.quarantine',
      '/tmp/dtoffice-stage/DT Office.app',
    ])
    expect(spawnDetachedSwap).toHaveBeenCalledWith(
      4242,
      '/Applications/DT Office.app',
      '/tmp/dtoffice-stage/DT Office.app',
      '/tmp/dtoffice-stage',
    )
  })
})
