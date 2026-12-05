import { createHash, generateKeyPairSync, sign } from 'node:crypto'
import { execFileSync } from 'node:child_process'
import { chmodSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { UpdateInfo } from 'electron-updater'
import {
  isAllowedUpdateDownloadUrl,
  isSquirrelSignatureError,
  isStrictlyNewerVersion,
  prepareAndInstallMacZipUpdate,
  resolveDownloadedUpdateFile,
  verifyFileEd25519Signature,
  verifyFileSha512,
  type MacZipUpdateDeps,
} from '../src/main/mac-zip-updater'

const tempDirs: string[] = []
// Ephemeral in-memory keypair generated strictly for tests (never persisted in repo).
const TEST_KEYS = generateKeyPairSync('ed25519', {
  publicKeyEncoding: { type: 'spki', format: 'pem' },
  privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
})
const FAKE_ARCHIVE_BYTES = Buffer.from('verified-update-archive-bytes')
const VALID_TEST_SIG = sign(null, FAKE_ARCHIVE_BYTES, TEST_KEYS.privateKey).toString('base64')
const VALID_TEST_SHA512 = createHash('sha512').update(FAKE_ARCHIVE_BYTES).digest('base64')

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
    expectedSha512: VALID_TEST_SHA512,
    expectedVersion: '1.0.1',
    currentVersion: '1.0.0',
    signature: VALID_TEST_SIG,
    publicKeys: [TEST_KEYS.publicKey],
    downloadUrl: 'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT-Office-1.0.1-arm64-mac.zip',
    existsSync: () => true,
    statSize: () => FAKE_ARCHIVE_BYTES.length,
    canWritePath: async () => true,
    verifyEd25519: async () => true,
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
      downloadUrl: null,
      expectedSize: null,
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

  it('verifies a real Ed25519 signed file, and rejects missing, wrong-key, or 1-byte tampered archives', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'mac-zip-ed25519-'))
    tempDirs.push(dir)
    const zipPath = join(dir, 'DT-Office-1.0.8-arm64-mac.zip')
    const sigPath = `${zipPath}.sig`
    const payload = Buffer.from('real-mac-zip-payload-contents')
    writeFileSync(zipPath, payload)
    const sigB64 = sign(null, payload, TEST_KEYS.privateKey).toString('base64')
    writeFileSync(sigPath, sigB64, 'utf8')
    const sha512 = createHash('sha512').update(payload).digest('base64')

    // 1. Real Ed25519 signature verification passes
    expect(await verifyFileEd25519Signature(zipPath, sigB64, [TEST_KEYS.publicKey])).toBe(true)

    const run = vi.fn(async (cmd: string) => {
      if (cmd === 'plutil') {
        return JSON.stringify({
          CFBundleIdentifier: 'com.genoffice.app',
          CFBundleShortVersionString: '1.0.8',
          CFBundleExecutable: 'DT Office',
        })
      }
      return ''
    })
    const spawnSwap = vi.fn()
    const baseRealDeps: MacZipUpdateDeps = {
      platform: 'darwin',
      packaged: true,
      pid: 999,
      exePath: '/Applications/DT Office.app/Contents/MacOS/DT Office',
      resourcesPath: '/Applications/DT Office.app/Contents/Resources',
      env: {},
      zipPath,
      sigPath,
      expectedSha512: sha512,
      expectedVersion: '1.0.8',
      currentVersion: '1.0.7',
      publicKeys: [TEST_KEYS.publicKey],
      downloadUrl:
        'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.8/DT-Office-1.0.8-arm64-mac.zip',
      canWritePath: async () => true,
      existsSync: (p) => p === zipPath || p === sigPath || p === '/Applications/DT Office.app' || p.endsWith('DT Office'),
      run,
      readDir: () => ['DT Office.app'],
      makeTempDir: () => join(dir, 'stage'),
      removeDir: vi.fn(),
      spawnDetachedSwap: spawnSwap,
    }
    // Valid .sig -> succeeds
    expect(await prepareAndInstallMacZipUpdate(baseRealDeps)).toEqual({ ok: true })
    expect(spawnSwap).toHaveBeenCalledTimes(1)

    // 2. Missing .sig -> refused BEFORE ditto/xattr
    const runMissing = vi.fn(async () => '')
    const swapMissing = vi.fn()
    const missingOutcome = await prepareAndInstallMacZipUpdate({
      ...baseRealDeps,
      sigPath: join(dir, 'nonexistent.sig'),
      fetchSignature: async () => null,
      run: runMissing,
      spawnDetachedSwap: swapMissing,
    })
    expect(missingOutcome.ok).toBe(false)
    expect(missingOutcome.reason).toBe('integrity-failed')
    expect(runMissing).not.toHaveBeenCalled()
    expect(swapMissing).not.toHaveBeenCalled()

    // 3. Wrong signature (signed by another Ed25519 key) -> refused BEFORE ditto/xattr
    const otherKey = generateKeyPairSync('ed25519', {
      publicKeyEncoding: { type: 'spki', format: 'pem' },
      privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
    })
    const wrongSig = sign(null, payload, otherKey.privateKey).toString('base64')
    const runWrong = vi.fn(async () => '')
    const swapWrong = vi.fn()
    const wrongOutcome = await prepareAndInstallMacZipUpdate({
      ...baseRealDeps,
      signature: wrongSig,
      run: runWrong,
      spawnDetachedSwap: swapWrong,
    })
    expect(wrongOutcome.ok).toBe(false)
    expect(wrongOutcome.reason).toBe('integrity-failed')
    expect(runWrong).not.toHaveBeenCalled()
    expect(swapWrong).not.toHaveBeenCalled()

    // 4. Archive modified by 1 byte (even if attacker forged matching SHA-512) -> refused
    const tampered = Buffer.from(payload)
    tampered[0] ^= 0x01
    writeFileSync(zipPath, tampered)
    const tamperedSha512 = createHash('sha512').update(tampered).digest('base64')
    const runTampered = vi.fn(async () => '')
    const swapTampered = vi.fn()
    const tamperedOutcome = await prepareAndInstallMacZipUpdate({
      ...baseRealDeps,
      expectedSha512: tamperedSha512,
      run: runTampered,
      spawnDetachedSwap: swapTampered,
    })
    expect(tamperedOutcome.ok).toBe(false)
    expect(tamperedOutcome.reason).toBe('integrity-failed')
    expect(runTampered).not.toHaveBeenCalled()
    expect(swapTampered).not.toHaveBeenCalled()

    // 5. Fail-closed when public key list is empty
    writeFileSync(zipPath, payload)
    const emptyKeyOutcome = await prepareAndInstallMacZipUpdate({
      ...baseRealDeps,
      publicKeys: [],
    })
    expect(emptyKeyOutcome.ok).toBe(false)
    expect(emptyKeyOutcome.reason).toBe('integrity-failed')
  })

  it('enforces anti-downgrade, HTTPS GitHub Releases host allowlist, and size limits', async () => {
    expect(isStrictlyNewerVersion('1.0.8', '1.0.7')).toBe(true)
    expect(isStrictlyNewerVersion('1.0.7', '1.0.7')).toBe(false)
    expect(isStrictlyNewerVersion('1.0.6', '1.0.7')).toBe(false)
    expect(isStrictlyNewerVersion('1.0.8', '1.0.8-beta.1')).toBe(true)
    expect(isStrictlyNewerVersion('1.0.8-beta.1', '1.0.8')).toBe(false)

    expect(
      isAllowedUpdateDownloadUrl(
        'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.8/app.zip',
      ),
    ).toBe(true)
    expect(isAllowedUpdateDownloadUrl('https://objects.githubusercontent.com/a/b.zip')).toBe(true)
    expect(isAllowedUpdateDownloadUrl('http://github.com/a/b.zip')).toBe(false)
    expect(isAllowedUpdateDownloadUrl('https://evil.example.com/a/b.zip')).toBe(false)

    // Older version rejected
    const runDowngrade = vi.fn(async () => '')
    const downgrade = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        expectedVersion: '1.0.0',
        currentVersion: '1.0.7',
        run: runDowngrade,
      }),
    )
    expect(downgrade.ok).toBe(false)
    expect(downgrade.error).toContain('not newer')
    expect(runDowngrade).not.toHaveBeenCalled()

    // Foreign host rejected
    const badHost = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        downloadUrl: 'https://evil.example.com/DT-Office-1.0.1-arm64-mac.zip',
      }),
    )
    expect(badHost.ok).toBe(false)
    expect(badHost.reason).toBe('integrity-failed')

    // Non-HTTPS host rejected
    const httpHost = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        downloadUrl: 'http://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/app.zip',
      }),
    )
    expect(httpHost.ok).toBe(false)
    expect(httpHost.reason).toBe('integrity-failed')

    // Oversized archive rejected
    const oversized = await prepareAndInstallMacZipUpdate(
      makeBaseDeps({
        maxArchiveBytes: 10,
        statSize: () => 11,
      }),
    )
    expect(oversized.ok).toBe(false)
    expect(oversized.reason).toBe('integrity-failed')
    expect(oversized.error).toContain('size')
  })

  it('gen-update-key.mjs refuses in-repo paths, writes 0600 key outside repo, and sign-update.mjs signs cleanly', async () => {
    const repoRoot = resolve(__dirname, '../../..')
    const genScript = resolve(repoRoot, 'scripts/gen-update-key.mjs')
    const signScript = resolve(repoRoot, 'scripts/sign-update.mjs')

    // Refuses key path inside repo
    expect(() =>
      execFileSync(process.execPath, [genScript, '--out', resolve(repoRoot, 'leaked.pem')], {
        stdio: 'pipe',
      }),
    ).toThrow()

    // Writes 0600 private key outside repo and prints SPKI public key
    const dir = mkdtempSync(join(tmpdir(), 'dt-key-script-test-'))
    tempDirs.push(dir)
    const keyOut = join(dir, 'priv.pem')
    const pubPem = execFileSync(process.execPath, [genScript, '--out', keyOut], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'pipe'],
    })
    expect(pubPem).toContain('BEGIN PUBLIC KEY')
    if (process.platform !== 'win32') {
      expect(statSync(keyOut).mode & 0o777).toBe(0o600)
      chmodSync(keyOut, 0o600)
    }

    const zipPath = join(dir, 'update.zip')
    writeFileSync(zipPath, 'sample-zip-payload')
    execFileSync(process.execPath, [signScript, '--zip', zipPath, '--key', keyOut], {
      stdio: 'pipe',
    })
    const sigText = readFileSync(`${zipPath}.sig`, 'utf8')
    expect(await verifyFileEd25519Signature(zipPath, sigText, [pubPem])).toBe(true)
  })
})
