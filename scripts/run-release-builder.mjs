#!/usr/bin/env node
/**
 * Release wrapper for electron-builder that sources GH_TOKEN from environment
 * secrets or the OS credential store instead of plaintext electron-builder.env.
 */
import { execFileSync, spawnSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const shellDir = resolve(here, '../apps/shell')
const args = ['--config', 'electron-builder.cjs', ...process.argv.slice(2)]
const publishing = args.some((a) => a === '--publish' || a.startsWith('--publish='))
const buildingMac =
  args.includes('--mac') ||
  args.includes('-m') ||
  (process.platform === 'darwin' && !args.includes('--win') && !args.includes('--linux'))
const buildingWin =
  args.includes('--win') ||
  args.includes('-w') ||
  (process.platform === 'win32' && !args.includes('--mac') && !args.includes('--linux'))

function tryCommand(bin, cmdArgs) {
  try {
    const out = execFileSync(bin, cmdArgs, {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
      timeout: 5000,
    }).trim()
    return out || null
  } catch {
    return null
  }
}

function resolvePublishToken() {
  const fromEnv = process.env.GH_TOKEN?.trim()
  if (fromEnv) return fromEnv
  if (process.platform === 'darwin') {
    const fromKeychain = tryCommand('security', [
      'find-generic-password',
      '-s',
      'dt-office-gh-token',
      '-w',
    ])
    if (fromKeychain) return fromKeychain
  }
  return tryCommand('gh', ['auth', 'token'])
}

const env = { ...process.env, DTOFFICE_REQUIRE_NATIVE: '1' }
const plaintextEnvPath = join(shellDir, 'electron-builder.env')

const hasUpdateSigningKey = Boolean(
  env.UPDATE_SIGNING_KEY_PATH?.trim() || env.UPDATE_SIGNING_KEY?.trim(),
)
if (publishing && (buildingMac || buildingWin)) {
  if (!hasUpdateSigningKey) {
    console.error(
      '[release] Missing Ed25519 update signing key for macOS/Windows release. Set UPDATE_SIGNING_KEY_PATH (path to private PEM outside repo) or UPDATE_SIGNING_KEY (PEM secret). See docs/updater-signing.md.',
    )
    process.exit(1)
  }
  const guardScript = join(here, 'release-signing-guard.mjs')
  try {
    execFileSync(process.execPath, [guardScript, '--check-key'], { env, stdio: 'inherit' })
  } catch {
    process.exit(1)
  }
  env.DTOFFICE_REQUIRE_UPDATE_SIG = '1'
  env.DTOFFICE_RELEASE_PUBLISH = '1'
}

if (publishing) {
  const token = resolvePublishToken()
  if (!token) {
    console.error(
      existsSync(plaintextEnvPath)
        ? '[release] Refusing plaintext apps/shell/electron-builder.env fallback. Set GH_TOKEN in CI/env or store it in macOS Keychain (service: "dt-office-gh-token") / `gh auth login`, then remove the plaintext file.'
        : '[release] Missing GH_TOKEN for publish. Provide GH_TOKEN via CI secrets, environment variable, macOS Keychain ("dt-office-gh-token"), or `gh auth login`.',
    )
    process.exit(1)
  }
  env.GH_TOKEN = token
}

const bin = resolve(
  shellDir,
  '../../node_modules/.bin',
  process.platform === 'win32' ? 'electron-builder.cmd' : 'electron-builder',
)
const res = spawnSync(bin, args, {
  cwd: shellDir,
  env,
  stdio: 'inherit',
  shell: process.platform === 'win32',
})
process.exit(res.status ?? 1)
