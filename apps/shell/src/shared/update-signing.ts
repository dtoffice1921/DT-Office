import { createHash, createPublicKey, verify } from 'node:crypto'
import { createReadStream, existsSync, readFileSync, statSync } from 'node:fs'
import { basename } from 'node:path'

/**
 * Embedded Ed25519 SPKI public keys (PEM) trusted for detached update
 * manifest signatures (.sig) on both macOS (.zip.sig) and Windows (.exe.sig).
 * Generate a keypair outside the repo with
 * `node scripts/gen-update-key.mjs --out <path>` and paste the public key here.
 *
 * Fail-closed when empty: unsigned or unconfigured builds refuse fallback
 * macOS ZIP and Windows NSIS installs cleanly instead of trusting unsigned YAML hashes.
 */
export const UPDATE_PUBLIC_KEYS: readonly string[] = [
  '-----BEGIN PUBLIC KEY-----\nMCowBQYDK2VwAyEADUGGS/9YaN0TnFiQYRtwY8REmVPI6+xtZyat3mGDl5c=\n-----END PUBLIC KEY-----\n',
]

/** Maximum accepted update package size (1 GiB). */
export const MAX_UPDATE_ARCHIVE_BYTES = 1024 * 1024 * 1024
/** Maximum accepted detached signature manifest size (4 KiB). */
export const MAX_SIGNATURE_BYTES = 4096
/** Domain separation prefix for v1 update manifests. */
export const UPDATE_MANIFEST_DOMAIN_V1 = 'dt-office-update/v1'

export type UpdateManifestPlatform = 'win32' | 'darwin' | 'linux'

export interface SignedUpdateManifest {
  v: 1
  platform: UpdateManifestPlatform
  version: string
  file: string
  size: number
  sha512: string
  signature: string
}

const MANIFEST_REQUIRED_KEYS = [
  'v',
  'platform',
  'version',
  'file',
  'size',
  'sha512',
  'signature',
] as const

/** Hosts allowed to serve update archives and detached .sig manifests over HTTPS. */
export const ALLOWED_UPDATE_HOSTS = new Set([
  'github.com',
  'objects.githubusercontent.com',
  'release-assets.githubusercontent.com',
  'github-releases.githubusercontent.com',
])

/** Validate that a remote update asset URL uses HTTPS and an approved host. */
export function isAllowedUpdateDownloadUrl(
  rawUrl: string,
  extraAllowedHosts?: readonly string[],
): boolean {
  let parsed: URL
  try {
    parsed = new URL(rawUrl)
  } catch {
    return false
  }
  if (parsed.protocol !== 'https:' || parsed.username || parsed.password) return false
  const host = parsed.hostname.toLowerCase()
  if (ALLOWED_UPDATE_HOSTS.has(host)) return true
  if (extraAllowedHosts?.some((allowed) => allowed.toLowerCase() === host)) return true
  return false
}

function tryDecodeUriComponent(segment: string): string {
  try {
    return decodeURIComponent(segment)
  } catch {
    return segment
  }
}

/**
 * Encode a relative asset path from `latest.yml` / `latest-mac.yml` without
 * double-encoding already percent-encoded `%20` sequences or path separators.
 */
export function encodeRelativeFeedPath(relPath: string): string {
  return relPath
    .split('/')
    .filter((seg, i) => i > 0 || seg !== '')
    .map((seg) => encodeURIComponent(tryDecodeUriComponent(seg)))
    .join('/')
}

/**
 * Resolve an update asset URL strictly from `latest*.yml` (`info.files` / `info.path`)
 * combined with baked `app-update.yml` feed/GitHub configuration, rather than
 * synthesizing hardcoded filenames.
 */
export function resolveFeedAssetUrl(
  rawEntryUrl: string,
  version: string,
  feedBase: string | null,
  releasesBaseUrl: string,
  vPrefixedTagName = true,
): string | null {
  const trimmed = rawEntryUrl.trim()
  if (!trimmed) return null
  if (/^[a-z][a-z0-9+.-]*:/i.test(trimmed)) {
    try {
      return new URL(trimmed).toString()
    } catch {
      return null
    }
  }
  const encodedRel = encodeRelativeFeedPath(trimmed)
  if (!encodedRel) return null
  if (feedBase) {
    try {
      return new URL(encodedRel, feedBase).toString()
    } catch {
      return null
    }
  }
  const normalizedBase = releasesBaseUrl.replace(/\/latest\/?$/, '').replace(/\/+$/, '')
  const cleanVer = version.trim().replace(/^v/i, '')
  const tag = vPrefixedTagName ? `v${cleanVer}` : version.trim()
  return `${normalizedBase}/download/${encodeURIComponent(tag)}/${encodedRel}`
}

/**
 * Derive candidate detached `.sig` URLs from a resolved asset download URL:
 * 1. Explicit `.sig` URL override (if supplied).
 * 2. Exact asset pathname + `.sig` (handles dots, `%20`, spaces, query params).
 * 3. GitHub-normalized dot variant when the asset filename contains whitespace
 *    (GitHub Releases converts uploaded spaces to `.`).
 */
export function deriveCandidateSignatureUrls(
  downloadUrl?: string | null,
  explicitSigUrl?: string | null,
): string[] {
  const candidates: string[] = []
  const pushUnique = (raw?: string | null): void => {
    if (!raw || !raw.trim()) return
    try {
      const normalized = new URL(raw.trim()).toString()
      if (!candidates.includes(normalized)) candidates.push(normalized)
    } catch {
      if (!candidates.includes(raw.trim())) candidates.push(raw.trim())
    }
  }

  pushUnique(explicitSigUrl)
  if (downloadUrl && downloadUrl.trim()) {
    try {
      const parsed = new URL(downloadUrl.trim())
      const exact = new URL(parsed.toString())
      exact.pathname = `${exact.pathname}.sig`
      pushUnique(exact.toString())

      const slashIdx = parsed.pathname.lastIndexOf('/')
      const dirPrefix = parsed.pathname.slice(0, slashIdx + 1)
      const encodedName = parsed.pathname.slice(slashIdx + 1)
      const decodedName = tryDecodeUriComponent(encodedName)
      if (/\s/.test(decodedName)) {
        const dotName = decodedName.replace(/\s+/g, '.')
        const dotUrl = new URL(parsed.toString())
        dotUrl.pathname = `${dirPrefix}${encodeURIComponent(dotName)}.sig`
        pushUnique(dotUrl.toString())
      }
    } catch {
      pushUnique(`${downloadUrl.trim()}.sig`)
    }
  }

  return candidates
}

interface ParsedSemver {
  nums: [number, number, number]
  prerelease: string[]
}

const STRICT_SEMVER_RE =
  /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?(?:\+[0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*)?$/

/** True strictly when `raw` uses canonical SemVer without a `"v"` prefix. */
export function isCanonicalUpdateVersion(raw: string): boolean {
  if (typeof raw !== 'string') return false
  const trimmed = raw.trim()
  return trimmed === raw && STRICT_SEMVER_RE.test(trimmed)
}

/**
 * Normalize CLI/tag release versions (stripping an optional leading `v`/`V`) to
 * canonical SemVer without a `"v"` prefix, or return `null` when malformed.
 */
export function normalizeUpdateVersion(raw: string): string | null {
  if (typeof raw !== 'string') return null
  const stripped = raw.trim().replace(/^v/i, '')
  if (!STRICT_SEMVER_RE.test(stripped)) return null
  return stripped
}

function parseSemver(raw: string): ParsedSemver | null {
  if (typeof raw !== 'string') return null
  const trimmed = raw.trim()
  if (trimmed !== raw) return null
  const match = STRICT_SEMVER_RE.exec(trimmed)
  if (!match) return null
  const major = Number(match[1])
  const minor = Number(match[2])
  const patch = Number(match[3])
  if (
    !Number.isSafeInteger(major) ||
    !Number.isSafeInteger(minor) ||
    !Number.isSafeInteger(patch)
  ) {
    return null
  }
  const prerelease = match[4] ? match[4].split('.') : []
  return { nums: [major, minor, patch], prerelease }
}

/** Returns >0 if a > b, <0 if a < b, 0 if equal (or NaN when unparseable). */
export function compareVersions(a: string, b: string): number {
  const pa = parseSemver(a)
  const pb = parseSemver(b)
  if (!pa || !pb) return Number.NaN
  for (let i = 0; i < 3; i++) {
    const na = pa.nums[i]!
    const nb = pb.nums[i]!
    if (na !== nb) return na > nb ? 1 : -1
  }
  // Release > pre-release for the same major.minor.patch
  if (pa.prerelease.length === 0 && pb.prerelease.length > 0) return 1
  if (pa.prerelease.length > 0 && pb.prerelease.length === 0) return -1
  const preLen = Math.max(pa.prerelease.length, pb.prerelease.length)
  for (let i = 0; i < preLen; i++) {
    const xa = pa.prerelease[i]
    const xb = pb.prerelease[i]
    if (xa === undefined) return -1
    if (xb === undefined) return 1
    const aNum = /^\d+$/.test(xa)
    const bNum = /^\d+$/.test(xb)
    if (aNum && bNum) {
      const diff = Number(xa) - Number(xb)
      if (diff !== 0) return diff > 0 ? 1 : -1
    } else if (aNum !== bNum) {
      return aNum ? -1 : 1
    } else if (xa !== xb) {
      return xa > xb ? 1 : -1
    }
  }
  return 0
}

/** True strictly when candidate is newer than current (anti-downgrade gate). */
export function isStrictlyNewerVersion(candidate: string, current: string): boolean {
  const cmp = compareVersions(candidate, current)
  return !Number.isNaN(cmp) && cmp > 0
}

function decodeStrictBase64OfLength(raw: string, expectedBytes: number): Buffer | null {
  if (/[\r\n]/.test(raw)) return null
  const trimmed = raw.trim()
  if (!trimmed || trimmed.length > MAX_SIGNATURE_BYTES) return null
  if (!/^[A-Za-z0-9+/]+={0,2}$/.test(trimmed)) return null
  const buf = Buffer.from(trimmed, 'base64')
  if (buf.length !== expectedBytes) return null
  // Reject non-canonical base64 padding/trailing bits
  if (buf.toString('base64') !== trimmed) return null
  return buf
}

/**
 * Construct the domain-separated canonical signing string from parsed manifest fields
 * (never sign or verify over raw JSON formatting).
 */
export function buildUpdateManifestSigningMessage(fields: {
  platform: UpdateManifestPlatform
  version: string
  file: string
  size: number
  sha512: string
}): string {
  return (
    `${UPDATE_MANIFEST_DOMAIN_V1}\n` +
    `${fields.platform}\n` +
    `${fields.version}\n` +
    `${fields.file}\n` +
    `${String(fields.size)}\n` +
    `${fields.sha512}`
  )
}

/** Strictly parse and validate a v1 JSON `.sig` manifest (rejecting unknown v, missing/extra fields, bad types). */
export function parseSignedUpdateManifest(
  rawJson: string,
  maxArchiveBytes: number = MAX_UPDATE_ARCHIVE_BYTES,
): SignedUpdateManifest | null {
  if (typeof rawJson !== 'string') return null
  if (Buffer.byteLength(rawJson, 'utf8') > MAX_SIGNATURE_BYTES) return null
  let parsed: unknown
  try {
    parsed = JSON.parse(rawJson)
  } catch {
    return null
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null
  const obj = parsed as Record<string, unknown>
  const keys = Object.keys(obj)
  if (keys.length !== MANIFEST_REQUIRED_KEYS.length) return null
  for (const requiredKey of MANIFEST_REQUIRED_KEYS) {
    if (!Object.hasOwn(obj, requiredKey)) return null
  }
  if (obj.v !== 1) return null
  if (obj.platform !== 'win32' && obj.platform !== 'darwin' && obj.platform !== 'linux') return null
  if (
    typeof obj.version !== 'string' ||
    !obj.version ||
    /[\r\n]/.test(obj.version) ||
    obj.version.trim() !== obj.version ||
    !parseSemver(obj.version)
  ) {
    return null
  }
  if (
    typeof obj.file !== 'string' ||
    !obj.file ||
    obj.file === '.' ||
    obj.file === '..' ||
    /[\\/\r\n]/.test(obj.file) ||
    obj.file.trim() !== obj.file
  ) {
    return null
  }
  if (
    typeof obj.size !== 'number' ||
    !Number.isSafeInteger(obj.size) ||
    obj.size <= 0 ||
    obj.size > maxArchiveBytes
  ) {
    return null
  }
  if (typeof obj.sha512 !== 'string' || !decodeStrictBase64OfLength(obj.sha512, 64)) {
    return null
  }
  if (typeof obj.signature !== 'string' || !decodeStrictBase64OfLength(obj.signature, 64)) {
    return null
  }
  return {
    v: 1,
    platform: obj.platform,
    version: obj.version,
    file: obj.file,
    size: obj.size,
    sha512: obj.sha512,
    signature: obj.signature,
  }
}

/** Verify the Ed25519 signature over the canonical string reconstructed from `manifest` fields. */
export function verifyManifestEd25519Signature(
  manifest: SignedUpdateManifest,
  publicKeyPems: readonly string[] = UPDATE_PUBLIC_KEYS,
): boolean {
  if (!publicKeyPems.length) return false
  const sig = decodeStrictBase64OfLength(manifest.signature, 64)
  if (!sig) return false
  const payload = Buffer.from(buildUpdateManifestSigningMessage(manifest), 'utf8')
  for (const pem of publicKeyPems) {
    const trimmedPem = pem.trim()
    if (!trimmedPem) continue
    try {
      const key = createPublicKey(trimmedPem)
      if (key.asymmetricKeyType !== 'ed25519') continue
      if (verify(null, payload, key, sig)) return true
    } catch {
      // ignore malformed key and continue checking remaining trusted keys
    }
  }
  return false
}

export async function defaultFetchSignatureText(
  rawUrl: string,
  allowedHosts?: readonly string[],
): Promise<string | null> {
  let current = rawUrl
  for (let hop = 0; hop < 5; hop++) {
    if (!isAllowedUpdateDownloadUrl(current, allowedHosts)) return null
    const res = await fetch(current, { redirect: 'manual' })
    if (res.status >= 300 && res.status < 400) {
      const location = res.headers.get('location')
      if (!location) return null
      current = new URL(location, current).toString()
      continue
    }
    if (!res.ok) return null
    const lenHeader = res.headers.get('content-length')
    if (lenHeader && Number(lenHeader) > MAX_SIGNATURE_BYTES) return null
    const text = await res.text()
    if (Buffer.byteLength(text, 'utf8') > MAX_SIGNATURE_BYTES) return null
    return text
  }
  return null
}

/** Stream-compute SHA-512 base64 digest without loading the full archive into memory. */
export function verifyFileSha512(filePath: string, expectedBase64Sha512: string): Promise<boolean> {
  return new Promise((resolvePromise) => {
    const hash = createHash('sha512')
    const stream = createReadStream(filePath)
    stream.on('data', (chunk) => hash.update(chunk))
    stream.on('error', () => resolvePromise(false))
    stream.on('end', () => {
      resolvePromise(hash.digest('base64') === expectedBase64Sha512)
    })
  })
}

export interface SignedUpdateVerifyDeps {
  filePath: string | null
  expectedSha512?: string | null
  /** When true, require expectedSha512 from feed metadata alongside manifest sha512. */
  requireSha512?: boolean
  expectedVersion: string
  /** Currently installed app version; REQUIRED so anti-downgrade can never be skipped. */
  currentVersion: string
  /** Running (or target) platform ('win32' | 'darwin'); defaults to process.platform. */
  platform?: NodeJS.Platform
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
    manifest: SignedUpdateManifest,
    publicKeyPems: readonly string[],
  ) => Promise<boolean> | boolean
  verifySha512?: (filePath: string, expectedBase64: string) => Promise<boolean>
}

export interface SignedUpdateVerifyOutcome {
  ok: boolean
  reason?: 'missing-file' | 'integrity-failed'
  error?: string
  resolvedSignature?: string
  manifest?: SignedUpdateManifest
}

function artifactFilenameOf(filePath: string): string {
  return filePath.includes('\\')
    ? filePath.slice(filePath.lastIndexOf('\\') + 1)
    : basename(filePath)
}

/**
 * Authoritative fail-closed verification for v1 signed update manifests (.zip / .exe):
 * enforces mandatory `currentVersion` anti-downgrade using the **signed** manifest
 * version, strict JSON schema, matching platform/filename/size, canonical domain-separated
 * Ed25519 signature over reconstructed fields against `UPDATE_PUBLIC_KEYS`, and streaming
 * SHA-512 verification (never reading the full archive into memory).
 */
function allowTestVerificationHooks(): boolean {
  return process.env.NODE_ENV === 'test'
}

export async function verifySignedUpdateArtifact(
  deps: SignedUpdateVerifyDeps,
): Promise<SignedUpdateVerifyOutcome> {
  if (typeof deps.currentVersion !== 'string' || !deps.currentVersion.trim()) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Refusing update: current application version is missing.',
    }
  }
  if (!isCanonicalUpdateVersion(deps.currentVersion)) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: current application version "${deps.currentVersion}" must use canonical SemVer without "v" prefix.`,
    }
  }
  if (typeof deps.expectedVersion !== 'string' || !deps.expectedVersion.trim()) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Refusing update: feed version is missing.',
    }
  }
  if (!isCanonicalUpdateVersion(deps.expectedVersion)) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: feed version "${deps.expectedVersion}" must use canonical SemVer without "v" prefix.`,
    }
  }
  const runtimePlatform = deps.platform ?? process.platform
  if (runtimePlatform !== 'win32' && runtimePlatform !== 'darwin' && runtimePlatform !== 'linux') {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: unsupported platform "${runtimePlatform}".`,
    }
  }

  const testHooksEnabled = allowTestVerificationHooks()
  const checkExists = (testHooksEnabled ? deps.existsSync : undefined) ?? existsSync
  const customStatSize = testHooksEnabled ? deps.statSize : undefined
  const customReadSignatureFile = testHooksEnabled ? deps.readSignatureFile : undefined
  const customFetchSignature = testHooksEnabled ? deps.fetchSignature : undefined
  const customVerifyEd25519 = testHooksEnabled ? deps.verifyEd25519 : undefined
  const customVerifySha512 = testHooksEnabled ? deps.verifySha512 : undefined
  if (!deps.filePath || !checkExists(deps.filePath)) {
    return {
      ok: false,
      reason: 'missing-file',
      error: 'Downloaded update archive was not found. Please retry the download.',
    }
  }
  if (
    deps.downloadUrl &&
    !isAllowedUpdateDownloadUrl(deps.downloadUrl, deps.allowedDownloadHosts)
  ) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Update download URL is not from an approved HTTPS release host.',
    }
  }

  const maxArchiveBytes = deps.maxArchiveBytes ?? MAX_UPDATE_ARCHIVE_BYTES
  let archiveSize: number
  try {
    archiveSize = customStatSize ? customStatSize(deps.filePath) : statSync(deps.filePath).size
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

  if (deps.requireSha512 && !deps.expectedSha512) {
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
        if (!customReadSignatureFile && statSync(candidateSigPath).size > MAX_SIGNATURE_BYTES) {
          signatureText = null
        } else {
          const raw = (customReadSignatureFile ?? ((p) => readFileSync(p, 'utf8')))(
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
        signatureText = await (customFetchSignature ?? defaultFetchSignatureText)(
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
      error: 'Update signed manifest (.sig) is missing or exceeds size limits.',
    }
  }

  const manifest = parseSignedUpdateManifest(signatureText, maxArchiveBytes)
  if (!manifest) {
    try {
      const rawObj = JSON.parse(signatureText) as { version?: unknown }
      if (
        rawObj &&
        typeof rawObj === 'object' &&
        typeof rawObj.version === 'string' &&
        /^v/i.test(rawObj.version.trim())
      ) {
        return {
          ok: false,
          reason: 'integrity-failed',
          error: `Refusing update: signed manifest version "${rawObj.version}" must use canonical SemVer without "v" prefix.`,
        }
      }
    } catch {
      // fall through to generic malformed error
    }
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Update signed manifest (.sig) is malformed or has an unsupported format.',
    }
  }

  if (manifest.platform !== runtimePlatform) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: manifest platform "${manifest.platform}" does not match "${runtimePlatform}".`,
    }
  }

  const actualFilename = artifactFilenameOf(deps.filePath)
  if (manifest.file !== actualFilename) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: manifest file "${manifest.file}" does not match "${actualFilename}".`,
    }
  }

  if (manifest.size !== archiveSize) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: installer size (${archiveSize}) does not match signed manifest (${manifest.size}).`,
    }
  }

  if (manifest.version !== deps.expectedVersion) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: signed manifest version "${manifest.version}" does not match feed version "${deps.expectedVersion}".`,
    }
  }

  // Anti-downgrade check strictly compares the SIGNED manifest version against currentVersion.
  if (!isStrictlyNewerVersion(manifest.version, deps.currentVersion)) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: `Refusing update: signed version ${manifest.version} is not newer than ${deps.currentVersion}.`,
    }
  }

  const verifyEd = customVerifyEd25519 ?? ((m, keys) => verifyManifestEd25519Signature(m, keys))
  if (!(await verifyEd(manifest, trustedKeys))) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Downloaded update manifest failed Ed25519 signature verification. Please retry.',
    }
  }

  if (deps.expectedSha512 && deps.expectedSha512 !== manifest.sha512) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Update metadata digest does not match signed manifest.',
    }
  }

  // Verify the archive bytes strictly by streaming SHA-512 against the signed manifest.
  const verifySha = customVerifySha512 ?? verifyFileSha512
  if (!(await verifySha(deps.filePath, manifest.sha512))) {
    return {
      ok: false,
      reason: 'integrity-failed',
      error: 'Downloaded update failed integrity verification. Please retry.',
    }
  }

  return { ok: true, resolvedSignature: signatureText, manifest }
}
