#!/usr/bin/env node
/**
 * Release-time signing & verification guard for Ed25519 detached update signatures.
 *
 * Enforces all four release invariants:
 *   (a) Fails if embedded `UPDATE_PUBLIC_KEYS` is empty.
 *   (b) Derives the SPKI public key from the private signing key and fails if it
 *       does not match any key in `UPDATE_PUBLIC_KEYS`.
 *   (c) Re-verifies every generated `.sig` against the final artifact bytes using
 *       the app's own `verifyFileEd25519Signature` function.
 *   (d) Verifies that `<artifact>.sig` basename & directory strictly match the artifact.
 */
import { createPrivateKey, createPublicKey } from 'node:crypto'
import { existsSync, readFileSync, statSync } from 'node:fs'
import { basename, dirname, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import {
  UPDATE_PUBLIC_KEYS,
  verifyFileEd25519Signature,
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
export function assertReleaseSigningConfigured({
  privateKeyPem,
  publicKeys = UPDATE_PUBLIC_KEYS,
}) {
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
 * and verify the signature bytes using the app's exact `verifyFileEd25519Signature`.
 */
export async function verifySignedReleaseArtifact({
  artifactPath,
  sigPath,
  publicKeys = UPDATE_PUBLIC_KEYS,
  verifyFn = verifyFileEd25519Signature,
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
  const sigText = readFileSync(resolvedSig, 'utf8')
  const valid = await verifyFn(resolvedArtifact, sigText, publicKeys)
  if (!valid) {
    throw new Error(
      `Release signature self-check failed using app verifier on "${resolvedArtifact}" with "${resolvedSig}".`,
    )
  }
  return true
}

function parseCliArgs(argv) {
  let checkKey = false
  let verifyArtifact = ''
  let sigPath = ''
  let keyPath = ''
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i]
    if (arg === '--check-key') checkKey = true
    else if (arg === '--verify' && argv[i + 1]) verifyArtifact = argv[++i]
    else if (arg === '--sig' && argv[i + 1]) sigPath = argv[++i]
    else if ((arg === '--key' || arg === '-k') && argv[i + 1]) keyPath = argv[++i]
    else throw new Error(`Unknown argument: ${arg}`)
  }
  return { checkKey, verifyArtifact, sigPath, keyPath }
}

async function runCli() {
  const { checkKey, verifyArtifact, sigPath, keyPath } = parseCliArgs(process.argv)
  if (!checkKey && !verifyArtifact) {
    console.error(
      'Usage: node scripts/release-signing-guard.mjs (--check-key | --verify <artifact> [--sig <artifact.sig>]) [--key <private.pem>]',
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
