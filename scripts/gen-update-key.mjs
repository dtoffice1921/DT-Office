#!/usr/bin/env node
/**
 * Generate an Ed25519 keypair for detached macOS update archive signing.
 *
 * The private key MUST be written outside the repository (mode 0600).
 * The public key PEM is printed to stdout so it can be embedded into
 * apps/shell/src/shared/update-signing.ts (UPDATE_PUBLIC_KEYS, re-exported by mac-zip-updater.ts).
 */
import { generateKeyPairSync } from 'node:crypto'
import { chmodSync, existsSync, mkdirSync, realpathSync, writeFileSync } from 'node:fs'
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..')

function parseArgs(argv) {
  let outPath = ''
  let force = false
  for (let i = 2; i < argv.length; i++) {
    if ((argv[i] === '--out' || argv[i] === '-o') && argv[i + 1]) {
      outPath = argv[++i]
    } else if (argv[i] === '--force') {
      force = true
    } else if (!argv[i].startsWith('-') && !outPath) {
      outPath = argv[i]
    } else {
      throw new Error(`Unknown argument: ${argv[i]}`)
    }
  }
  return { outPath, force }
}

function realizedPath(abs) {
  const tail = []
  let cur = abs
  while (!existsSync(cur)) {
    tail.unshift(basename(cur))
    const parent = dirname(cur)
    if (parent === cur) break
    cur = parent
  }
  const real = existsSync(cur) ? realpathSync(cur) : cur
  return tail.length ? join(real, ...tail) : real
}

function isInsideRepo(targetPath) {
  const repoReal = realizedPath(REPO_ROOT)
  const targetReal = realizedPath(targetPath)
  const rel = relative(repoReal, targetReal)
  return rel === '' || (rel !== '..' && !rel.startsWith(`..${sep}`) && !isAbsolute(rel))
}

function main() {
  const { outPath, force } = parseArgs(process.argv)
  if (!outPath) {
    console.error(
      'Usage: node scripts/gen-update-key.mjs --out /path/outside/repo/dt-office-update-ed25519.pem [--force]',
    )
    process.exit(2)
  }

  const resolvedOut = resolve(outPath)
  if (isInsideRepo(resolvedOut)) {
    console.error(
      `Refusing to write private key inside the repository: ${resolvedOut}\nChoose a secure location outside ${REPO_ROOT} (e.g. ~/.secrets/dt-office-update-ed25519.pem).`,
    )
    process.exit(1)
  }
  if (existsSync(resolvedOut) && !force) {
    console.error(`Refusing to overwrite existing key at ${resolvedOut} (pass --force to replace).`)
    process.exit(1)
  }

  const { publicKey, privateKey } = generateKeyPairSync('ed25519', {
    publicKeyEncoding: { type: 'spki', format: 'pem' },
    privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
  })

  mkdirSync(dirname(resolvedOut), { recursive: true })
  writeFileSync(resolvedOut, privateKey, { encoding: 'utf8', mode: 0o600 })
  if (process.platform !== 'win32') {
    chmodSync(resolvedOut, 0o600)
  }

  process.stderr.write(`Private key written (0600) to: ${resolvedOut}\n`)
  process.stderr.write(
    'Embed the public key below into UPDATE_PUBLIC_KEYS in apps/shell/src/main/mac-zip-updater.ts:\n\n',
  )
  process.stdout.write(publicKey)
}

try {
  main()
} catch (err) {
  console.error(err instanceof Error ? err.message : String(err))
  process.exit(1)
}
