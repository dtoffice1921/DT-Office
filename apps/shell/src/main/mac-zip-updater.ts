import { execFile, spawn } from 'node:child_process'
import {
  constants,
  existsSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
} from 'node:fs'
import { access } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import type { UpdateInfo } from 'electron-updater'
import {
  ALLOWED_UPDATE_HOSTS,
  compareVersions,
  defaultFetchSignatureText,
  deriveCandidateSignatureUrls,
  encodeRelativeFeedPath,
  isAllowedUpdateDownloadUrl,
  isStrictlyNewerVersion,
  MAX_SIGNATURE_BYTES,
  MAX_UPDATE_ARCHIVE_BYTES,
  resolveFeedAssetUrl,
  UPDATE_PUBLIC_KEYS,
  verifyFileEd25519Signature,
  verifyFileSha512,
} from '../shared/update-signing'
import { isEphemeralInstall } from './cli-link'
import { macAppBundlePath } from './default-app'
import { LSREGISTER_PATH, MAC_BUNDLE_ID } from './mac-install-maintenance'

export {
  ALLOWED_UPDATE_HOSTS,
  compareVersions,
  deriveCandidateSignatureUrls,
  encodeRelativeFeedPath,
  isAllowedUpdateDownloadUrl,
  isStrictlyNewerVersion,
  MAX_SIGNATURE_BYTES,
  MAX_UPDATE_ARCHIVE_BYTES,
  resolveFeedAssetUrl,
  UPDATE_PUBLIC_KEYS,
  verifyFileEd25519Signature,
  verifyFileSha512,
}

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
  /** Currently installed app version; update must be strictly newer (anti-downgrade). */
  currentVersion?: string | null
  /** Explicit detached signature file path; defaults to `${zipPath}.sig`. */
  sigPath?: string | null
  /** Inline base64/raw Ed25519 signature (overrides sigPath/sigUrl). */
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
    filePath: string,
    signatureText: string,
    publicKeyPems: readonly string[],
  ) => Promise<boolean>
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
      return lower.endsWith('.zip') || lower.endsWith('.exe')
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

export interface SignedUpdateVerifyDeps {
  filePath: string | null
  expectedSha512?: string | null
  /** When true, require expectedSha512 to be present as a secondary integrity digest. */
  requireSha512?: boolean
  expectedVersion?: string
  currentVersion?: string | null
  sigPath?: string | null
  signature?: string | null
  downloadUrl?: string | null
  sigUrl?: string | null
  allowedDownloadHosts?: readonly string[]
  maxArchiveBytes?: number
  publicKeys?: readonly string[]
  existsSync?: (path: string) => boolean
  statSize?: (path: string) => number
  readSignatureFile?: (path: string) => string
  fetchSignature?: (url: string, allowedHosts?: readonly string[]) => Promise<string | null>
  verifyEd25519?: (
    filePath: string,
    signatureText: string,
    publicKeyPems: readonly string[],
  ) => Promise<boolean>
  verifySha512?: (filePath: string, expectedBase64: string) => Promise<boolean>
}

export interface SignedUpdateVerifyOutcome {
  ok: boolean
  reason?: 'missing-file' | 'integrity-failed'
  error?: string
  resolvedSignature?: string
}

/**
 * Shared fail-closed verification for downloaded update packages (.zip / .exe):
 * validates file existence, HTTPS allowlisted host, anti-downgrade version,
 * size bounds, detached Ed25519 `.sig` (<= 4 KiB) against `UPDATE_PUBLIC_KEYS`,
 * and secondary SHA-512 integrity check.
 */
export async function verifySignedUpdateArtifact(
  deps: SignedUpdateVerifyDeps,
): Promise<SignedUpdateVerifyOutcome> {
  const checkExists = deps.existsSync ?? existsSync
  if (!deps.filePath || !checkExists(deps.filePath)) {
    return {
      ok: false,
      reason: 'missing-file',
      error: 'Downloaded update archive was not found. Please retry the download.',
    }
  }
  if (deps.downloadUrl && !isAllowedUpdateDownloadUrl(deps.downloadUrl, deps.allowedDownloadHosts)) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Update download URL is not from an approved HTTPS release host.',
    }
  }
  if (
    deps.currentVersion &&
    (!deps.expectedVersion || !isStrictlyNewerVersion(deps.expectedVersion, deps.currentVersion))
  ) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: version ${deps.expectedVersion || '(unknown)'} is not newer than ${deps.currentVersion}.`,
    }
  }

  const maxArchiveBytes = deps.maxArchiveBytes ?? MAX_UPDATE_ARCHIVE_BYTES
  let archiveSize: number
  try {
    archiveSize = deps.statSize ? deps.statSize(deps.filePath) : statSync(deps.filePath).size
  } catch {
    archiveSize = -1
  }
  if (!Number.isFinite(archiveSize) || archiveSize <= 0 || archiveSize > maxArchiveBytes) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Downloaded update exceeds the maximum allowed archive size.',
    }
  }

  if (deps.requireSha512 !== false && !deps.expectedSha512) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Update verification checksum is missing.',
    }
  }

  const trustedKeys = deps.publicKeys ?? UPDATE_PUBLIC_KEYS
  if (!trustedKeys.length) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error:
        'Update signing public keys are not configured (UPDATE_PUBLIC_KEYS is empty). Refusing unverified installer.',
    }
  }

  let signatureText: string | null =
    typeof deps.signature === 'string' && deps.signature.trim().length > 0
      ? deps.signature.trim()
      : null
  if (!signatureText) {
    const candidateSigPath = deps.sigPath ?? `${deps.filePath}.sig`
    if (checkExists(candidateSigPath)) {
      try {
        if (!deps.readSignatureFile && statSync(candidateSigPath).size > MAX_SIGNATURE_BYTES) {
          signatureText = null
        } else {
          const raw = (deps.readSignatureFile ?? ((p) => readFileSync(p, 'utf8')))(
            candidateSigPath,
          ).trim()
          signatureText = Buffer.byteLength(raw, 'utf8') <= MAX_SIGNATURE_BYTES ? raw : null
        }
      } catch {
        signatureText = null
      }
    }
  }
  if (!signatureText) {
    const candidateSigUrls = deriveCandidateSignatureUrls(deps.downloadUrl, deps.sigUrl)
    for (const sigUrl of candidateSigUrls) {
      if (!isAllowedUpdateDownloadUrl(sigUrl, deps.allowedDownloadHosts)) {
        return {
          ok: false,
          reason: 'integrity-failed',
          error: 'Update signature URL is not from an approved HTTPS release host.',
        }
      }
      try {
        signatureText = await (deps.fetchSignature ?? defaultFetchSignatureText)(
          sigUrl,
          deps.allowedDownloadHosts,
        )
      } catch {
        signatureText = null
      }
      if (signatureText) break
    }
  }
  if (!signatureText) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Update Ed25519 signature (.sig) is missing. Cannot verify package authenticity.',
    }
  }

  const verifyEd =
    deps.verifyEd25519 ??
    ((p, sig, keys) => verifyFileEd25519Signature(p, sig, keys, maxArchiveBytes))
  if (!(await verifyEd(deps.filePath, signatureText, trustedKeys))) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Downloaded update failed Ed25519 signature verification. Please retry.',
    }
  }

  // SHA-512 remains as a secondary archive integrity check when metadata supplies it.
  if (deps.expectedSha512) {
    const verifySha = deps.verifySha512 ?? verifyFileSha512
    if (!(await verifySha(deps.filePath, deps.expectedSha512))) {
      return {
        ok: false,
        reason: 'integrity-failed',
        error: 'Downloaded update failed integrity verification. Please retry.',
      }
    }
  }

  return { ok: true, resolvedSignature: signatureText }
}

/**
 * Fallback installer for macOS when Squirrel.Mac rejects code-signature validation
 * (e.g. adhoc/unsigned builds): re-verifies the downloaded ZIP's Ed25519 `.sig`
 * and SHA-512 hash, extracts with `ditto`, verifies CFBundleIdentifier and version,
 * then swaps the running bundle in-place once the app quits.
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
        'DT Office does not have write permission for the installation folder. Download and replace it manually.',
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
      throw new Error('Update bundle identifier does not match DT Office.')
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
