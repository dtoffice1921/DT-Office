#!/usr/bin/env node
/**
 * Release-time signing & verification guard for Ed25519 v1 signed update manifests.
 *
 * Enforces all four release invariants:
 *   (a) Fails if embedded `UPDATE_PUBLIC_KEYS` is empty.
 *   (b) Derives the SPKI public key from the private signing key and fails if it
 *       does not match any key in `UPDATE_PUBLIC_KEYS`.
 *   (c) Re-verifies every generated `.sig` manifest against the final artifact bytes
 *       using the app's exact `verifySignedUpdateArtifact` function.
 *   (d) Verifies that `<artifact>.sig` basename & directory strictly match the artifact.
 */
import { createPrivateKey, createPublicKey } from 'node:crypto'
import { existsSync, readFileSync, statSync } from 'node:fs'
import { basename, dirname, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import {
  normalizeUpdateVersion,
  UPDATE_PUBLIC_KEYS,
  verifySignedUpdateArtifact,
} from '../apps/shell/src/shared/update-signing.ts'

export function loadPrivateSigningKeyPem(env = process.env, cliKeyPath = '') {
  const filePath = cliKeyPath || env.UPDATE_SIGNING_KEY_PATH?.trim()
  if (filePath) {
    const resolved = resolve(filePath)
    if (!existsSync(resolved)) {
      throw new Error(`Signing key file not found: ${resolved}`)
    }
    return readFileSync(resolved, 'utf8')
  }
  const inlinePem = env.UPDATE_SIGNING_KEY?.trim()
  if (inlinePem) {
    return inlinePem.includes('-----BEGIN') ? inlinePem.replace(/\\n/g, '\n') : inlinePem
  }
  throw new Error(
    'Missing Ed25519 private signing key. Set UPDATE_SIGNING_KEY_PATH or UPDATE_SIGNING_KEY.',
  )
}

function normalizedSpkiDer(keyObject) {
  return keyObject.export({ type: 'spki', format: 'der' })
}

export function deriveEd25519SpkiDer(privateKeyPem) {
  const privateKey = createPrivateKey(privateKeyPem)
  if (privateKey.asymmetricKeyType !== 'ed25519') {
    throw new Error(`Expected an Ed25519 private key, got ${privateKey.asymmetricKeyType}`)
  }
  return normalizedSpkiDer(createPublicKey(privateKey))
}

/**
 * (a) & (b): Require non-empty `UPDATE_PUBLIC_KEYS` and verify the private key's
 * derived SPKI public key matches an embedded public key.
 */
export function assertReleaseSigningConfigured({ privateKeyPem, publicKeys = UPDATE_PUBLIC_KEYS }) {
  if (!Array.isArray(publicKeys) || publicKeys.length === 0) {
    throw new Error(
      'Refusing release: UPDATE_PUBLIC_KEYS in apps/shell/src/shared/update-signing.ts is empty. Embed the release public key before building a signed release.',
    )
  }
  const derivedDer = deriveEd25519SpkiDer(privateKeyPem)
  for (const pem of publicKeys) {
    if (typeof pem !== 'string' || !pem.trim()) continue
    try {
      const pubKey = createPublicKey(pem.trim())
      if (pubKey.asymmetricKeyType !== 'ed25519') continue
      if (Buffer.compare(derivedDer, normalizedSpkiDer(pubKey)) === 0) {
        return true
      }
    } catch {
      // Ignore malformed entry and continue searching embedded keys.
    }
  }
  throw new Error(
    'Refusing release: private signing key public half does not match any key in UPDATE_PUBLIC_KEYS.',
  )
}

/**
 * (a), (c) & (d): Verify `.sig` filename/location strictly matches the artifact,
 * and verify the v1 signed manifest + streaming SHA-512 using the app's exact
 * `verifySignedUpdateArtifact` function.
 */
export async function verifySignedReleaseArtifact({
  artifactPath,
  sigPath,
  version,
  platform,
  publicKeys = UPDATE_PUBLIC_KEYS,
  verifyArtifactFn = verifySignedUpdateArtifact,
}) {
  if (!Array.isArray(publicKeys) || publicKeys.length === 0) {
    throw new Error(
      'Refusing release artifact: UPDATE_PUBLIC_KEYS in apps/shell/src/shared/update-signing.ts is empty.',
    )
  }
  const resolvedArtifact = resolve(artifactPath)
  const resolvedSig = resolve(sigPath ?? `${resolvedArtifact}.sig`)
  if (!existsSync(resolvedArtifact) || !statSync(resolvedArtifact).isFile()) {
    throw new Error(`Release artifact not found: ${resolvedArtifact}`)
  }
  if (!existsSync(resolvedSig) || !statSync(resolvedSig).isFile()) {
    throw new Error(`Detached signature file not found: ${resolvedSig}`)
  }
  const expectedSigName = `${basename(resolvedArtifact)}.sig`
  if (
    basename(resolvedSig) !== expectedSigName ||
    dirname(resolvedSig) !== dirname(resolvedArtifact)
  ) {
    throw new Error(
      `Detached signature path mismatch: expected "${expectedSigName}" next to "${resolvedArtifact}", got "${resolvedSig}".`,
    )
  }

  const lower = resolvedArtifact.toLowerCase()
  const targetPlatform =
    platform ??
    (lower.endsWith('.exe')
      ? 'win32'
      : lower.endsWith('.zip')
        ? 'darwin'
        : lower.endsWith('.appimage')
          ? 'linux'
          : '')
  if (targetPlatform !== 'win32' && targetPlatform !== 'darwin' && targetPlatform !== 'linux') {
    throw new Error(`Unsupported or unrecognized release artifact platform: ${resolvedArtifact}`)
  }
  const expectedVersion = version ? normalizeUpdateVersion(version) : null
  if (!expectedVersion) {
    throw new Error(
      `Release version "${version ?? ''}" is missing or not valid SemVer (expected e.g. "1.0.8").`,
    )
  }

  const outcome = await verifyArtifactFn({
    filePath: resolvedArtifact,
    sigPath: resolvedSig,
    expectedVersion,
    currentVersion: '0.0.0',
    platform: targetPlatform,
    publicKeys,
    requireSha512: false,
  })
  if (!outcome.ok) {
    throw new Error(
      outcome.error ??
        `Release manifest self-check failed using app verifier on "${resolvedArtifact}".`,
    )
  }
  return true
}

function defaultShellVersion() {
  const here = dirname(fileURLToPath(import.meta.url))
  const pkgPath = resolve(here, '../apps/shell/package.json')
  return JSON.parse(readFileSync(pkgPath, 'utf8')).version
}

function parseCliArgs(argv) {
  let checkKey = false
  let verifyArtifact = ''
  let sigPath = ''
  let keyPath = ''
  let version = ''
  let platform = ''
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i]
    if (arg === '--check-key') checkKey = true
    else if (arg === '--verify' && argv[i + 1]) verifyArtifact = argv[++i]
    else if (arg === '--sig' && argv[i + 1]) sigPath = argv[++i]
    else if ((arg === '--key' || arg === '-k') && argv[i + 1]) keyPath = argv[++i]
    else if ((arg === '--version' || arg === '-v') && argv[i + 1]) version = argv[++i]
    else if ((arg === '--platform' || arg === '-p') && argv[i + 1]) platform = argv[++i]
    else throw new Error(`Unknown argument: ${arg}`)
  }
  return { checkKey, verifyArtifact, sigPath, keyPath, version, platform }
}

async function runCli() {
  const { checkKey, verifyArtifact, sigPath, keyPath, version, platform } = parseCliArgs(
    process.argv,
  )
  if (!checkKey && !verifyArtifact) {
    console.error(
      'Usage: node scripts/release-signing-guard.mjs (--check-key | --verify <artifact> [--version <x.y.z>] [--platform win32|darwin] [--sig <artifact.sig>]) [--key <private.pem>]',
    )
    process.exit(2)
  }
  if (checkKey) {
    const privateKeyPem = loadPrivateSigningKeyPem(process.env, keyPath)
    assertReleaseSigningConfigured({ privateKeyPem })
    console.log('[release-signing-guard] Verified UPDATE_PUBLIC_KEYS matches private signing key.')
  }
  if (verifyArtifact) {
    await verifySignedReleaseArtifact({
      artifactPath: verifyArtifact,
      sigPath: sigPath || undefined,
      version: version || defaultShellVersion(),
      platform: platform || undefined,
    })
    console.log(`[release-signing-guard] Verified release signature for ${resolve(verifyArtifact)}`)
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  runCli().catch((err) => {
    console.error(`[release-signing-guard] ${err instanceof Error ? err.message : String(err)}`)
    process.exit(1)
  })
}
