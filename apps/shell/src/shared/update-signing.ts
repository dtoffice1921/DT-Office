import { createHash, createPublicKey, verify } from 'node:crypto'
import { createReadStream, statSync } from 'node:fs'
import { readFile } from 'node:fs/promises'

/**
 * Embedded Ed25519 SPKI public keys (PEM) trusted for detached update
 * signatures (.sig) on both macOS (.zip.sig) and Windows (.exe.sig).
 * Generate a keypair outside the repo with
 * `node scripts/gen-update-key.mjs --out <path>` and paste the public key here.
 *
 * Fail-closed when empty: unsigned or unconfigured builds refuse fallback
 * macOS ZIP and Windows NSIS installs cleanly instead of trusting unsigned YAML hashes.
 */
export const UPDATE_PUBLIC_KEYS: readonly string[] = []

/** Maximum accepted update package size (1 GiB). */
export const MAX_UPDATE_ARCHIVE_BYTES = 1024 * 1024 * 1024
/** Maximum accepted detached signature file size (4 KiB). */
export const MAX_SIGNATURE_BYTES = 4096

/** Hosts allowed to serve update archives and detached .sig files over HTTPS. */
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
  nums: number[]
  prerelease: string[]
}

function parseSemver(raw: string): ParsedSemver | null {
  const cleaned = raw.trim().replace(/^v/i, '').split('+')[0] ?? ''
  if (!cleaned) return null
  const dashIdx = cleaned.indexOf('-')
  const core = dashIdx === -1 ? cleaned : cleaned.slice(0, dashIdx)
  const pre = dashIdx === -1 ? '' : cleaned.slice(dashIdx + 1)
  const parts = core.split('.')
  if (parts.length === 0 || parts.some((p) => !/^\d+$/.test(p))) return null
  return {
    nums: parts.map((p) => Number(p)),
    prerelease: pre ? pre.split('.').filter(Boolean) : [],
  }
}

/** Returns >0 if a > b, <0 if a < b, 0 if equal (or NaN when unparseable). */
export function compareVersions(a: string, b: string): number {
  const pa = parseSemver(a)
  const pb = parseSemver(b)
  if (!pa || !pb) return Number.NaN
  const len = Math.max(pa.nums.length, pb.nums.length)
  for (let i = 0; i < len; i++) {
    const na = pa.nums[i] ?? 0
    const nb = pb.nums[i] ?? 0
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

function decodeEd25519Signature(signatureText: string): Buffer | null {
  const trimmed = signatureText.trim()
  if (!trimmed || trimmed.length > MAX_SIGNATURE_BYTES) return null
  if (!/^[A-Za-z0-9+/=]+$/.test(trimmed)) return null
  const buf = Buffer.from(trimmed, 'base64')
  return buf.length === 64 ? buf : null
}

/** Verify a detached Ed25519 base64 signature against one or more SPKI public keys. */
export async function verifyFileEd25519Signature(
  filePath: string,
  signatureText: string,
  publicKeyPems: readonly string[] = UPDATE_PUBLIC_KEYS,
  maxArchiveBytes: number = MAX_UPDATE_ARCHIVE_BYTES,
): Promise<boolean> {
  if (!publicKeyPems.length) return false
  const sig = decodeEd25519Signature(signatureText)
  if (!sig) return false
  let size: number
  try {
    size = statSync(filePath).size
  } catch {
    return false
  }
  if (size <= 0 || size > maxArchiveBytes) return false
  let archiveBytes: Buffer
  try {
    archiveBytes = await readFile(filePath)
  } catch {
    return false
  }
  if (archiveBytes.length !== size) return false
  for (const pem of publicKeyPems) {
    const trimmedPem = pem.trim()
    if (!trimmedPem) continue
    try {
      const key = createPublicKey(trimmedPem)
      if (key.asymmetricKeyType !== 'ed25519') continue
      if (verify(null, archiveBytes, key, sig)) return true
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
