#!/usr/bin/env node
/**
 * Create a detached Ed25519 v1 JSON manifest signature (.sig) for a macOS (.zip)
 * or Windows (.exe) update artifact.
 *
 * Private key source order:
 *   1. --key <path> (or positional argument after file)
 *   2. UPDATE_SIGNING_KEY_PATH env var (path to PKCS#8 PEM file)
 *   3. UPDATE_SIGNING_KEY env var (PKCS#8 PEM string, e.g. CI secret)
 */
import { createHash, createPrivateKey, sign } from 'node:crypto'
import { createReadStream, existsSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { basename, resolve } from 'node:path'
import {
  buildUpdateManifestSigningMessage,
  MAX_SIGNATURE_BYTES,
  normalizeUpdateVersion,
} from '../apps/shell/src/shared/update-signing.ts'

function parseArgs(argv) {
  let filePath = ''
  let keyPath = ''
  let outPath = ''
  let version = ''
  let platform = ''
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i]
    if (
      (arg === '--file' ||
        arg === '--artifact' ||
        arg === '--zip' ||
        arg === '-f' ||
        arg === '-z') &&
      argv[i + 1]
    ) {
      filePath = argv[++i]
    } else if ((arg === '--key' || arg === '-k') && argv[i + 1]) keyPath = argv[++i]
    else if ((arg === '--out' || arg === '-o') && argv[i + 1]) outPath = argv[++i]
    else if ((arg === '--version' || arg === '-v') && argv[i + 1]) version = argv[++i]
    else if ((arg === '--platform' || arg === '-p') && argv[i + 1]) platform = argv[++i]
    else if (!arg.startsWith('-') && !filePath) filePath = arg
    else if (!arg.startsWith('-') && !keyPath) keyPath = arg
    else throw new Error(`Unknown argument: ${arg}`)
  }
  return { filePath, keyPath, outPath, version, platform }
}

function loadPrivateKeyPem(cliKeyPath) {
  const filePath = cliKeyPath || process.env.UPDATE_SIGNING_KEY_PATH?.trim()
  if (filePath) {
    const resolved = resolve(filePath)
    if (!existsSync(resolved)) {
      throw new Error(`Signing key file not found: ${resolved}`)
    }
    return readFileSync(resolved, 'utf8')
  }
  const inlinePem = process.env.UPDATE_SIGNING_KEY?.trim()
  if (inlinePem) {
    // CI secrets sometimes encode newlines literally as "\n".
    return inlinePem.includes('-----BEGIN') ? inlinePem.replace(/\\n/g, '\n') : inlinePem
  }
  throw new Error(
    'Missing private key. Pass --key <path>, or set UPDATE_SIGNING_KEY_PATH / UPDATE_SIGNING_KEY.',
  )
}

function streamSha512Base64(filePath) {
  return new Promise((resolveHash, rejectHash) => {
    const hash = createHash('sha512')
    const stream = createReadStream(filePath)
    stream.on('data', (chunk) => hash.update(chunk))
    stream.on('error', rejectHash)
    stream.on('end', () => resolveHash(hash.digest('base64')))
  })
}

function resolvePlatform(explicitPlatform, filePath) {
  if (explicitPlatform) {
    if (
      explicitPlatform !== 'win32' &&
      explicitPlatform !== 'darwin' &&
      explicitPlatform !== 'linux'
    ) {
      throw new Error(
        `Unsupported --platform "${explicitPlatform}" (expected win32, darwin, or linux).`,
      )
    }
    return explicitPlatform
  }
  const lower = filePath.toLowerCase()
  if (lower.endsWith('.exe')) return 'win32'
  if (lower.endsWith('.zip')) return 'darwin'
  if (lower.endsWith('.appimage')) return 'linux'
  throw new Error('Cannot infer target platform from filename; pass --platform win32|darwin|linux.')
}

async function main() {
  const { filePath, keyPath, outPath, version, platform } = parseArgs(process.argv)
  if (!filePath || !version) {
    console.error(
      'Usage: node scripts/sign-update.mjs --file <release.zip|Setup.exe|DTOffice.AppImage> --version <x.y.z> [--platform win32|darwin|linux] [--key <private.pem>] [--out <artifact.sig>]',
    )
    process.exit(2)
  }

  const resolvedFile = resolve(filePath)
  if (!existsSync(resolvedFile) || !statSync(resolvedFile).isFile()) {
    throw new Error(`Update artifact not found: ${resolvedFile}`)
  }

  const targetPlatform = resolvePlatform(platform.trim(), resolvedFile)
  const cleanVersion = normalizeUpdateVersion(version)
  if (!cleanVersion) {
    throw new Error(
      `Invalid --version "${version}": expected canonical SemVer (e.g. "1.0.8" or "v1.0.8").`,
    )
  }
  const fileName = basename(resolvedFile)
  const size = statSync(resolvedFile).size
  if (!Number.isSafeInteger(size) || size <= 0) {
    throw new Error(`Invalid update artifact byte size (${size}): ${resolvedFile}`)
  }

  const pem = loadPrivateKeyPem(keyPath)
  const privateKey = createPrivateKey(pem)
  if (privateKey.asymmetricKeyType !== 'ed25519') {
    throw new Error(`Expected an Ed25519 private key, got ${privateKey.asymmetricKeyType}`)
  }

  const sha512 = await streamSha512Base64(resolvedFile)
  const canonicalMessage = buildUpdateManifestSigningMessage({
    platform: targetPlatform,
    version: cleanVersion,
    file: fileName,
    size,
    sha512,
  })
  const signature = sign(null, Buffer.from(canonicalMessage, 'utf8'), privateKey).toString('base64')
  const manifest = {
    v: 1,
    platform: targetPlatform,
    version: cleanVersion,
    file: fileName,
    size,
    sha512,
    signature,
  }
  const serialized = `${JSON.stringify(manifest)}\n`
  if (Buffer.byteLength(serialized, 'utf8') > MAX_SIGNATURE_BYTES) {
    throw new Error(`Generated manifest exceeds ${MAX_SIGNATURE_BYTES} bytes.`)
  }

  const resolvedOut = resolve(outPath || `${resolvedFile}.sig`)
  writeFileSync(resolvedOut, serialized, 'utf8')
  console.log(`[sign-update] Wrote signed v1 manifest: ${resolvedOut}`)
}

main().catch((err) => {
  console.error(`[sign-update] ${err instanceof Error ? err.message : String(err)}`)
  process.exit(1)
})
