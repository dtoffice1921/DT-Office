#!/usr/bin/env node
/**
 * Create a detached Ed25519 signature (.sig) for a macOS (.zip) or Windows (.exe)
 * update artifact.
 *
 * Private key source order:
 *   1. --key <path> (or 2nd positional argument)
 *   2. UPDATE_SIGNING_KEY_PATH env var (path to PKCS#8 PEM file)
 *   3. UPDATE_SIGNING_KEY env var (PKCS#8 PEM string, e.g. CI secret)
 */
import { createPrivateKey, sign } from 'node:crypto'
import { existsSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { resolve } from 'node:path'

function parseArgs(argv) {
  let filePath = ''
  let keyPath = ''
  let outPath = ''
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i]
    if ((arg === '--file' || arg === '--artifact' || arg === '--zip' || arg === '-f' || arg === '-z') && argv[i + 1]) {
      filePath = argv[++i]
    } else if ((arg === '--key' || arg === '-k') && argv[i + 1]) keyPath = argv[++i]
    else if ((arg === '--out' || arg === '-o') && argv[i + 1]) outPath = argv[++i]
    else if (!arg.startsWith('-') && !filePath) filePath = arg
    else if (!arg.startsWith('-') && !keyPath) keyPath = arg
    else throw new Error(`Unknown argument: ${arg}`)
  }
  return { filePath, keyPath, outPath }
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

function main() {
  const { filePath, keyPath, outPath } = parseArgs(process.argv)
  if (!filePath) {
    console.error(
      'Usage: node scripts/sign-update.mjs --file <release.zip|Setup.exe> [--key <private.pem>] [--out <artifact.sig>]',
    )
    process.exit(2)
  }

  const resolvedFile = resolve(filePath)
  if (!existsSync(resolvedFile) || !statSync(resolvedFile).isFile()) {
    throw new Error(`Update artifact not found: ${resolvedFile}`)
  }

  const pem = loadPrivateKeyPem(keyPath)
  const privateKey = createPrivateKey(pem)
  if (privateKey.asymmetricKeyType !== 'ed25519') {
    throw new Error(`Expected an Ed25519 private key, got ${privateKey.asymmetricKeyType}`)
  }

  const archiveBytes = readFileSync(resolvedFile)
  const signature = sign(null, archiveBytes, privateKey)
  const resolvedOut = resolve(outPath || `${resolvedFile}.sig`)
  writeFileSync(resolvedOut, `${signature.toString('base64')}\n`, 'utf8')
  console.log(`[sign-update] Wrote Ed25519 signature: ${resolvedOut}`)
}

try {
  main()
} catch (err) {
  console.error(`[sign-update] ${err instanceof Error ? err.message : String(err)}`)
  process.exit(1)
}
