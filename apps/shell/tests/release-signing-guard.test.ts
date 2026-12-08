import { createHash, createPublicKey, generateKeyPairSync, sign } from 'node:crypto'
import { execFileSync, spawnSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import {
  buildUpdateManifestSigningMessage,
  deriveCandidateSignatureUrls,
  encodeRelativeFeedPath,
  resolveFeedAssetUrl,
  UPDATE_PUBLIC_KEYS,
  verifySignedUpdateArtifact,
  type SignedUpdateManifest,
} from '../src/shared/update-signing'
// eslint-disable-next-line @typescript-eslint/ban-ts-comment
// @ts-ignore -- ESM release script imported directly to verify release guards
import {
  assertReleaseSigningConfigured,
  verifySignedReleaseArtifact,
} from '../../../scripts/release-signing-guard.mjs'

const tempDirs: string[] = []

function makeKeypair() {
  return generateKeyPairSync('ed25519', {
    publicKeyEncoding: { type: 'spki', format: 'pem' },
    privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
  })
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('update asset & .sig URL derivation (spaces, dots, %20, GitHub normalization)', () => {
  it('resolves asset URLs from latest.yml + app-update.yml without double-encoding %20', () => {
    expect(encodeRelativeFeedPath('DTOffice Setup 1.0.1.exe')).toBe('DTOffice%20Setup%201.0.1.exe')
    expect(encodeRelativeFeedPath('DTOffice%20Setup%201.0.1.exe')).toBe(
      'DTOffice%20Setup%201.0.1.exe',
    )

    expect(
      resolveFeedAssetUrl(
        'DTOffice Setup 1.0.1.exe',
        '1.0.1',
        null,
        'https://github.com/dtoffice1921/DT-Office/releases/latest',
      ),
    ).toBe(
      'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DTOffice%20Setup%201.0.1.exe',
    )

    expect(
      resolveFeedAssetUrl(
        'DTOffice-1.0.1-arm64-mac.zip',
        '1.0.1',
        'https://cdn.example.com/updates/latest/',
        'https://github.com/dtoffice1921/DT-Office/releases/latest',
      ),
    ).toBe('https://cdn.example.com/updates/latest/DTOffice-1.0.1-arm64-mac.zip')
  })

  it('derives .sig candidates including GitHub space-to-dot normalized asset names', () => {
    expect(
      deriveCandidateSignatureUrls(
        'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT Office Setup 1.0.1.exe',
      ),
    ).toEqual([
      'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT%20Office%20Setup%201.0.1.exe.sig',
      'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT.Office.Setup.1.0.1.exe.sig',
    ])

    expect(
      deriveCandidateSignatureUrls(
        'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT.Office-1.0.1-arm64-mac.zip',
      ),
    ).toEqual([
      'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT.Office-1.0.1-arm64-mac.zip.sig',
    ])
  })
})

describe('release-signing-guard', () => {
  it('(a) fails when UPDATE_PUBLIC_KEYS is empty and (b) fails when private key does not match', () => {
    const keysA = makeKeypair()
    const keysB = makeKeypair()

    expect(() =>
      assertReleaseSigningConfigured({ privateKeyPem: keysA.privateKey, publicKeys: [] }),
    ).toThrow(/UPDATE_PUBLIC_KEYS.*empty/i)

    expect(() =>
      assertReleaseSigningConfigured({
        privateKeyPem: keysA.privateKey,
        publicKeys: [keysB.publicKey],
      }),
    ).toThrow(/does not match/i)

    expect(
      assertReleaseSigningConfigured({
        privateKeyPem: keysA.privateKey,
        publicKeys: [keysB.publicKey, keysA.publicKey],
      }),
    ).toBe(true)
  })

  it('(c) re-verifies generated .sig with app verifier and (d) enforces matching .sig filename', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'release-guard-'))
    tempDirs.push(dir)
    const keys = makeKeypair()
    const keyFile = join(dir, 'priv.pem')
    const exePath = join(dir, 'DTOffice Setup 1.0.1.exe')
    const wrongNameSig = join(dir, 'wrong-name.exe.sig')
    writeFileSync(keyFile, keys.privateKey, { encoding: 'utf8', mode: 0o600 })
    writeFileSync(exePath, Buffer.from('windows-installer-bytes-v1.0.1'))

    const repoRoot = resolve(__dirname, '../../..')
    execFileSync(
      process.execPath,
      [
        resolve(repoRoot, 'scripts/sign-update.mjs'),
        '--file',
        exePath,
        '--version',
        '1.0.1',
        '--platform',
        'win32',
        '--key',
        keyFile,
      ],
      { encoding: 'utf8' },
    )
    const expectedSig = `${exePath}.sig`

    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: expectedSig,
        version: '1.0.1',
        platform: 'win32',
        publicKeys: [keys.publicKey],
        verifyArtifactFn: verifySignedUpdateArtifact,
      }),
    ).resolves.toBe(true)

    // (d) Mismatched .sig filename rejected even with valid signature contents
    const payload = Buffer.from('windows-installer-bytes-v1.0.1')
    const unsigned: Omit<SignedUpdateManifest, 'signature'> = {
      v: 1,
      platform: 'win32',
      version: '1.0.1',
      file: 'DTOffice Setup 1.0.1.exe',
      size: payload.length,
      sha512: createHash('sha512').update(payload).digest('base64'),
    }
    const wrongNameJson = JSON.stringify({
      ...unsigned,
      signature: sign(
        null,
        Buffer.from(buildUpdateManifestSigningMessage(unsigned), 'utf8'),
        keys.privateKey,
      ).toString('base64'),
    })
    writeFileSync(wrongNameSig, wrongNameJson, 'utf8')
    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: wrongNameSig,
        version: '1.0.1',
        platform: 'win32',
        publicKeys: [keys.publicKey],
        verifyArtifactFn: verifySignedUpdateArtifact,
      }),
    ).rejects.toThrow(/mismatch/i)

    // (c) Version mismatch (manifest signed 1.0.1 verified against 1.0.2) rejected,
    // while CLI tag form "v1.0.1" normalizes cleanly and malformed versions are rejected
    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: expectedSig,
        version: 'v1.0.1',
        platform: 'win32',
        publicKeys: [keys.publicKey],
        verifyArtifactFn: verifySignedUpdateArtifact,
      }),
    ).resolves.toBe(true)

    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: expectedSig,
        version: 'bad-version',
        platform: 'win32',
        publicKeys: [keys.publicKey],
        verifyArtifactFn: verifySignedUpdateArtifact,
      }),
    ).rejects.toThrow(/valid SemVer/i)

    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: expectedSig,
        version: '1.0.2',
        platform: 'win32',
        publicKeys: [keys.publicKey],
        verifyArtifactFn: verifySignedUpdateArtifact,
      }),
    ).rejects.toThrow(/version/i)

    // (c2) Tampered artifact byte rejected by exact app verifier
    writeFileSync(exePath, Buffer.from('tampered-installer-bytes-v1.0.1'))
    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: expectedSig,
        version: '1.0.1',
        platform: 'win32',
        publicKeys: [keys.publicKey],
        verifyArtifactFn: verifySignedUpdateArtifact,
      }),
    ).rejects.toThrow(/does not match|mismatch|failed/i)
  })

  it('embeds valid Ed25519 UPDATE_PUBLIC_KEYS and blocks run-release-builder publish when signing key mismatches', () => {
    expect(UPDATE_PUBLIC_KEYS.length).toBeGreaterThan(0)
    for (const pem of UPDATE_PUBLIC_KEYS) {
      expect(createPublicKey(pem.trim()).asymmetricKeyType).toBe('ed25519')
    }

    const dir = mkdtempSync(join(tmpdir(), 'release-cli-guard-'))
    tempDirs.push(dir)
    const mismatchedKeys = makeKeypair()
    const keyFile = join(dir, 'priv.pem')
    writeFileSync(keyFile, mismatchedKeys.privateKey, { encoding: 'utf8', mode: 0o600 })
    const repoRoot = resolve(__dirname, '../../..')

    const res = spawnSync(
      process.execPath,
      [resolve(repoRoot, 'scripts/run-release-builder.mjs'), '--win', '--publish'],
      {
        encoding: 'utf8',
        env: {
          ...process.env,
          GH_TOKEN: 'dummy-token-for-guard-test',
          UPDATE_SIGNING_KEY_PATH: keyFile,
        },
      },
    )
    expect(res.status).not.toBe(0)
    expect(res.stderr).toMatch(/does not match/i)
  })
})
