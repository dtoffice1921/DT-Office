import { execFile, spawn } from 'node:child_process'
import { constants, existsSync, mkdtempSync, readdirSync, rmSync } from 'node:fs'
import { access } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import type { UpdateInfo } from 'electron-updater'
import {
  ALLOWED_UPDATE_HOSTS,
  buildUpdateManifestSigningMessage,
  compareVersions,
  deriveCandidateSignatureUrls,
  encodeRelativeFeedPath,
  isAllowedUpdateDownloadUrl,
  isStrictlyNewerVersion,
  MAX_SIGNATURE_BYTES,
  MAX_UPDATE_ARCHIVE_BYTES,
  parseSignedUpdateManifest,
  resolveFeedAssetUrl,
  UPDATE_PUBLIC_KEYS,
  verifyFileSha512,
  verifyManifestEd25519Signature,
  verifySignedUpdateArtifact,
  type SignedUpdateManifest,
  type SignedUpdateVerifyDeps,
  type SignedUpdateVerifyOutcome,
} from '../shared/update-signing'
import { isEphemeralInstall } from './cli-link'
import { macAppBundlePath } from './default-app'
import { LSREGISTER_PATH, MAC_BUNDLE_ID } from './mac-install-maintenance'

export {
  ALLOWED_UPDATE_HOSTS,
  buildUpdateManifestSigningMessage,
  compareVersions,
  deriveCandidateSignatureUrls,
  encodeRelativeFeedPath,
  isAllowedUpdateDownloadUrl,
  isStrictlyNewerVersion,
  MAX_SIGNATURE_BYTES,
  MAX_UPDATE_ARCHIVE_BYTES,
  parseSignedUpdateManifest,
  resolveFeedAssetUrl,
  UPDATE_PUBLIC_KEYS,
  verifyFileSha512,
  verifyManifestEd25519Signature,
  verifySignedUpdateArtifact,
}
export type { SignedUpdateManifest, SignedUpdateVerifyDeps, SignedUpdateVerifyOutcome }

export interface MacZipUpdateDeps {
  platform: NodeJS.Platform
  packaged: boolean
  pid: number
  exePath: string
  resourcesPath: string
  env: NodeJS.ProcessEnv
  zipPath: string | null
  expectedSha512: string | null
  expectedVersion: string
  /** Currently installed app version (required for anti-downgrade check). */
  currentVersion: string
  /** Explicit detached signature file path; defaults to `${zipPath}.sig`. */
  sigPath?: string | null
  /** Inline JSON v1 signed manifest (overrides sigPath/sigUrl). */
  signature?: string | null
  /** HTTPS download URL for the update archive (validated against allowed hosts). */
  downloadUrl?: string | null
  /** Optional explicit .sig download URL; defaults to `${downloadUrl}.sig`. */
  sigUrl?: string | null
  /** Additional exact HTTPS hostnames (e.g. generic update feed host from app-update.yml). */
  allowedDownloadHosts?: readonly string[]
  /** Override archive size cap in bytes (defaults to MAX_UPDATE_ARCHIVE_BYTES). */
  maxArchiveBytes?: number
  /** Trusted Ed25519 SPKI public key PEMs (defaults to UPDATE_PUBLIC_KEYS). */
  publicKeys?: readonly string[]
  existsSync?: (path: string) => boolean
  statSize?: (path: string) => number
  readSignatureFile?: (path: string) => string
  fetchSignature?: (url: string, allowedHosts?: readonly string[]) => Promise<string | null>
  canWritePath?: (path: string) => Promise<boolean>
  verifyEd25519?: (
    manifest: SignedUpdateManifest,
    publicKeyPems: readonly string[],
  ) => Promise<boolean> | boolean
  verifySha512?: (filePath: string, expectedBase64: string) => Promise<boolean>
  run?: (cmd: string, args: string[]) => Promise<string>
  readDir?: (dir: string) => string[]
  makeTempDir?: () => string
  removeDir?: (dir: string) => void
  spawnDetachedSwap?: (
    pid: number,
    targetBundle: string,
    stagedApp: string,
    stagingDir: string,
  ) => void
}

export interface MacZipInstallOutcome {
  ok: boolean
  reason?: 'unsupported' | 'missing-file' | 'not-writable' | 'integrity-failed' | 'failed'
  error?: string
}

const SQUIRREL_SIGNATURE_PATTERNS = [
  /code signature/i,
  /could not get code signature/i,
  /team\s*id/i,
  /did not pass validation/i,
  /code requirement/i,
  /\bsignature\b/i,
  /\bshipit\b/i,
  /not signed/i,
]

export function isSquirrelSignatureError(message: string): boolean {
  return SQUIRREL_SIGNATURE_PATTERNS.some((pattern) => pattern.test(message))
}

function decodedAssetBasename(rawUrl: string): string {
  try {
    const p = new URL(rawUrl, 'https://metadata.invalid/').pathname
    const base = p.slice(p.lastIndexOf('/') + 1)
    try {
      return decodeURIComponent(base)
    } catch {
      return base
    }
  } catch {
    return rawUrl
  }
}

/**
 * Resolve the local downloaded update file path and its expected SHA-512 digest
 * from the `update-downloaded` event payload (and electron-updater internals as fallback).
 */
export function resolveDownloadedUpdateFile(
  info: UpdateInfo,
  updaterInstance?: unknown,
): {
  filePath: string | null
  expectedSha512: string | null
  downloadUrl: string | null
  sigUrl?: string | null
  expectedSize: number | null
} {
  const fromEvent = (info as { downloadedFile?: unknown }).downloadedFile
  const fromHelper = (
    updaterInstance as { downloadedUpdateHelper?: { file?: unknown } } | undefined
  )?.downloadedUpdateHelper?.file
  const filePath =
    typeof fromEvent === 'string' && fromEvent.length > 0
      ? fromEvent
      : typeof fromHelper === 'string' && fromHelper.length > 0
        ? fromHelper
        : null

  const files = Array.isArray(info.files) ? info.files : []
  const fileBase = filePath ? basename(filePath) : null
  const normalizedFileBase = fileBase ? fileBase.replace(/\s+/g, '.') : null
  const matched =
    (fileBase
      ? files.find((f) => {
          const decoded = decodedAssetBasename(f.url)
          return decoded === fileBase || decoded.replace(/\s+/g, '.') === normalizedFileBase
        })
      : undefined) ??
    files.find((f) => {
      const lower = decodedAssetBasename(f.url).toLowerCase()
      return lower.endsWith('.zip') || lower.endsWith('.exe') || lower.endsWith('.appimage')
    }) ??
    files[0]

  const directSha = (info as { sha512?: unknown }).sha512
  const expectedSha512 =
    typeof matched?.sha512 === 'string' && matched.sha512.length > 0
      ? matched.sha512
      : typeof directSha === 'string' && directSha.length > 0
        ? directSha
        : null

  const rawUrl = typeof matched?.url === 'string' && matched.url.length > 0 ? matched.url : null
  const downloadUrl = rawUrl && /^[a-z][a-z0-9+.-]*:/i.test(rawUrl) ? rawUrl : null

  const matchedBase = matched?.url ? decodedAssetBasename(matched.url) : fileBase
  const matchedDotBase = matchedBase ? matchedBase.replace(/\s+/g, '.') : null
  const sigEntry = matchedBase
    ? files.find((f) => {
        const decoded = decodedAssetBasename(f.url)
        return (
          decoded === `${matchedBase}.sig` ||
          (matchedDotBase !== null && decoded === `${matchedDotBase}.sig`)
        )
      })
    : undefined
  const rawSigUrl =
    typeof sigEntry?.url === 'string' && sigEntry.url.length > 0 ? sigEntry.url : null
  const sigUrl = rawSigUrl && /^[a-z][a-z0-9+.-]*:/i.test(rawSigUrl) ? rawSigUrl : null

  const expectedSize =
    typeof (matched as { size?: unknown } | undefined)?.size === 'number' &&
    Number.isFinite((matched as { size?: number }).size)
      ? (matched as { size: number }).size
      : null

  return {
    filePath,
    expectedSha512,
    downloadUrl,
    expectedSize,
    ...(sigUrl ? { sigUrl } : {}),
  }
}

function defaultExecFile(cmd: string, args: string[]): Promise<string> {
  return new Promise((resolvePromise, rejectPromise) => {
    execFile(cmd, args, { timeout: 60_000 }, (err, stdout) => {
      if (err) rejectPromise(err)
      else resolvePromise(String(stdout))
    })
  })
}

async function defaultCanWritePath(targetPath: string): Promise<boolean> {
  try {
    await access(targetPath, constants.W_OK)
    return true
  } catch {
    return false
  }
}

function defaultSpawnDetachedSwap(
  pid: number,
  targetBundle: string,
  stagedApp: string,
  stagingDir: string,
): void {
  // All variable paths are passed as positional parameters ($1-$5) with strict quoting.
  const script = [
    'PID="$1"; TARGET="$2"; STAGED="$3"; STAGE_ROOT="$4"; LSREG="$5"',
    'BACKUP="${TARGET}.updating-backup.$$"',
    'i=0',
    'while kill -0 "$PID" 2>/dev/null; do',
    '  i=$((i + 1))',
    '  if [ "$i" -ge 120 ]; then break; fi',
    '  sleep 0.25',
    'done',
    'sleep 0.5',
    'rm -rf "$BACKUP" 2>/dev/null || true',
    'if ! mv -f "$TARGET" "$BACKUP"; then exit 1; fi',
    'if ! mv -f "$STAGED" "$TARGET"; then',
    '  mv -f "$BACKUP" "$TARGET" 2>/dev/null || true',
    '  exit 1',
    'fi',
    'touch "$TARGET" 2>/dev/null || true',
    'if [ -x "$LSREG" ]; then "$LSREG" -f "$TARGET" >/dev/null 2>&1 || true; fi',
    'rm -rf "$BACKUP" "$STAGE_ROOT" 2>/dev/null || true',
    'open -n "$TARGET" --args --updated >/dev/null 2>&1 || open "$TARGET" --args --updated >/dev/null 2>&1 || true',
  ].join('\n')

  const child = spawn(
    '/bin/sh',
    ['-c', script, '_', String(pid), targetBundle, stagedApp, stagingDir, LSREGISTER_PATH],
    {
      detached: true,
      stdio: 'ignore',
    },
  )
  child.unref()
}

interface ParsedAppPlist {
  bundleId: string | null
  version: string | null
  executable: string | null
}

async function readStagedPlist(
  bundlePath: string,
  run: (cmd: string, args: string[]) => Promise<string>,
): Promise<ParsedAppPlist | null> {
  try {
    const raw = await run('plutil', [
      '-convert',
      'json',
      '-o',
      '-',
      join(bundlePath, 'Contents', 'Info.plist'),
    ])
    const parsed = JSON.parse(raw) as Record<string, unknown>
    return {
      bundleId: typeof parsed.CFBundleIdentifier === 'string' ? parsed.CFBundleIdentifier : null,
      version:
        typeof parsed.CFBundleShortVersionString === 'string'
          ? parsed.CFBundleShortVersionString
          : typeof parsed.CFBundleVersion === 'string'
            ? parsed.CFBundleVersion
            : null,
      executable: typeof parsed.CFBundleExecutable === 'string' ? parsed.CFBundleExecutable : null,
    }
  } catch {
    return null
  }
}

/**
 * Fallback installer for macOS when Squirrel.Mac rejects code-signature validation
 * (e.g. adhoc/unsigned builds): verifies the v1 signed manifest (`.sig`) and
 * streaming SHA-512 hash, extracts with `ditto`, verifies CFBundleIdentifier and
 * version, then swaps the running bundle in-place once the app quits.
 */
export async function prepareAndInstallMacZipUpdate(
  deps: MacZipUpdateDeps,
): Promise<MacZipInstallOutcome> {
  if (!deps.packaged || deps.platform !== 'darwin') {
    return { ok: false, reason: 'unsupported', error: 'macOS packaged install required' }
  }
  if (isEphemeralInstall(deps.resourcesPath, deps.env)) {
    return {
      ok: false,
      reason: 'not-writable',
      error: 'Cannot self-update while running from a read-only disk image or temporary folder.',
    }
  }
  const targetBundle = macAppBundlePath(deps.exePath)
  const checkExists = deps.existsSync ?? existsSync
  if (!targetBundle || !checkExists(targetBundle)) {
    return {
      ok: false,
      reason: 'not-writable',
      error: 'Could not locate the installed application bundle.',
    }
  }

  const verified = await verifySignedUpdateArtifact({
    filePath: deps.zipPath,
    expectedSha512: deps.expectedSha512,
    requireSha512: true,
    expectedVersion: deps.expectedVersion,
    currentVersion: deps.currentVersion,
    platform: deps.platform,
    sigPath: deps.sigPath,
    signature: deps.signature,
    downloadUrl: deps.downloadUrl,
    sigUrl: deps.sigUrl,
    allowedDownloadHosts: deps.allowedDownloadHosts,
    maxArchiveBytes: deps.maxArchiveBytes,
    publicKeys: deps.publicKeys,
    existsSync: checkExists,
    statSize: deps.statSize,
    readSignatureFile: deps.readSignatureFile,
    fetchSignature: deps.fetchSignature,
    verifyEd25519: deps.verifyEd25519,
    verifySha512: deps.verifySha512,
  })
  if (!deps.zipPath || !verified.ok) {
    return { ok: false, reason: verified.reason ?? 'missing-file', error: verified.error }
  }

  const canWrite = deps.canWritePath ?? defaultCanWritePath
  const resolvedTarget = resolve(targetBundle)
  if (!(await canWrite(dirname(resolvedTarget))) || !(await canWrite(resolvedTarget))) {
    return {
      ok: false,
      reason: 'not-writable',
      error:
        'DTOffice does not have write permission for the installation folder. Download and replace it manually.',
    }
  }

  const run = deps.run ?? defaultExecFile
  const readDir = deps.readDir ?? ((dir) => readdirSync(dir))
  const makeTemp = deps.makeTempDir ?? (() => mkdtempSync(join(tmpdir(), 'dtoffice-update-')))
  const removeDir = deps.removeDir ?? ((dir) => rmSync(dir, { recursive: true, force: true }))
  const spawnSwap = deps.spawnDetachedSwap ?? defaultSpawnDetachedSwap

  const stagingDir = makeTemp()
  try {
    await run('/usr/bin/ditto', ['-xk', deps.zipPath, stagingDir])
    const entries = readDir(stagingDir).filter((name) => name.endsWith('.app'))
    const preferredName = basename(resolvedTarget)
    const appName = entries.includes(preferredName) ? preferredName : entries[0]
    if (!appName) {
      throw new Error('Update archive does not contain an application bundle.')
    }
    const stagedApp = join(stagingDir, appName)
    const plist = await readStagedPlist(stagedApp, run)
    if (!plist || plist.bundleId !== MAC_BUNDLE_ID) {
      throw new Error('Update bundle identifier does not match DTOffice.')
    }
    if (deps.expectedVersion && plist.version && plist.version !== deps.expectedVersion) {
      throw new Error(
        `Update version mismatch (expected ${deps.expectedVersion}, got ${plist.version}).`,
      )
    }
    if (
      deps.currentVersion &&
      (!plist.version || !isStrictlyNewerVersion(plist.version, deps.currentVersion))
    ) {
      throw new Error(
        `Update version ${plist.version ?? '(missing)'} is not newer than installed ${deps.currentVersion}.`,
      )
    }
    if (!plist.executable || !checkExists(join(stagedApp, 'Contents', 'MacOS', plist.executable))) {
      throw new Error('Update application executable is missing.')
    }
    try {
      await run('xattr', ['-dr', 'com.apple.quarantine', stagedApp])
    } catch {
      // ignore if no quarantine attribute is present
    }
    spawnSwap(deps.pid, resolvedTarget, stagedApp, stagingDir)
    return { ok: true }
  } catch (err) {
    removeDir(stagingDir)
    return {
      ok: false,
      reason: 'failed',
      error: err instanceof Error ? err.message : String(err),
    }
  }
}
