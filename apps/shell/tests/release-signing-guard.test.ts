import { generateKeyPairSync, sign } from 'node:crypto'
import { execFileSync, spawnSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import {
  deriveCandidateSignatureUrls,
  encodeRelativeFeedPath,
  resolveFeedAssetUrl,
  verifyFileEd25519Signature,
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
    expect(encodeRelativeFeedPath('DT Office Setup 1.0.1.exe')).toBe('DT%20Office%20Setup%201.0.1.exe')
    expect(encodeRelativeFeedPath('DT%20Office%20Setup%201.0.1.exe')).toBe(
      'DT%20Office%20Setup%201.0.1.exe',
    )

    expect(
      resolveFeedAssetUrl(
        'DT Office Setup 1.0.1.exe',
        '1.0.1',
        null,
        'https://github.com/dtoffice1921/DT-Office/releases/latest',
      ),
    ).toBe(
      'https://github.com/dtoffice1921/DT-Office/releases/download/v1.0.1/DT%20Office%20Setup%201.0.1.exe',
    )

    expect(
      resolveFeedAssetUrl(
        'DT%20Office-1.0.1-arm64-mac.zip',
        '1.0.1',
        'https://cdn.example.com/updates/latest/',
        'https://github.com/dtoffice1921/DT-Office/releases/latest',
      ),
    ).toBe('https://cdn.example.com/updates/latest/DT%20Office-1.0.1-arm64-mac.zip')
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
    const exePath = join(dir, 'DT Office Setup 1.0.1.exe')
    const wrongNameSig = join(dir, 'wrong-name.exe.sig')
    writeFileSync(keyFile, keys.privateKey, { encoding: 'utf8', mode: 0o600 })
    writeFileSync(exePath, Buffer.from('windows-installer-bytes-v1.0.1'))

    const repoRoot = resolve(__dirname, '../../..')
    execFileSync(
      process.execPath,
      [resolve(repoRoot, 'scripts/sign-update.mjs'), '--file', exePath, '--key', keyFile],
      { encoding: 'utf8' },
    )
    const expectedSig = `${exePath}.sig`

    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: expectedSig,
        publicKeys: [keys.publicKey],
        verifyFn: verifyFileEd25519Signature,
      }),
    ).resolves.toBe(true)

    // (d) Mismatched .sig filename rejected even with valid signature contents
    const sigBytes = sign(null, Buffer.from('windows-installer-bytes-v1.0.1'), keys.privateKey).toString(
      'base64',
    )
    writeFileSync(wrongNameSig, sigBytes, 'utf8')
    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: wrongNameSig,
        publicKeys: [keys.publicKey],
        verifyFn: verifyFileEd25519Signature,
      }),
    ).rejects.toThrow(/mismatch/i)

    // (c) Tampered artifact byte rejected by exact app verifier
    writeFileSync(exePath, Buffer.from('tampered-installer-bytes-v1.0.1'))
    await expect(
      verifySignedReleaseArtifact({
        artifactPath: exePath,
        sigPath: expectedSig,
        publicKeys: [keys.publicKey],
        verifyFn: verifyFileEd25519Signature,
      }),
    ).rejects.toThrow(/failed/i)
  })

  it('blocks run-release-builder publish and guard CLI while UPDATE_PUBLIC_KEYS is empty in repo', () => {
    const dir = mkdtempSync(join(tmpdir(), 'release-cli-guard-'))
    tempDirs.push(dir)
    const keys = makeKeypair()
    const keyFile = join(dir, 'priv.pem')
    writeFileSync(keyFile, keys.privateKey, { encoding: 'utf8', mode: 0o600 })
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
    expect(res.stderr).toMatch(/UPDATE_PUBLIC_KEYS.*empty/i)
  })
})
