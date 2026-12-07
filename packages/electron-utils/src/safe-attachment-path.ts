import { realpathSync } from 'node:fs'
import { homedir } from 'node:os'
import { isAbsolute, normalize, resolve, sep } from 'node:path'

const SENSITIVE_DOT_NAMES = new Set([
  '.ssh',
  '.aws',
  '.gnupg',
  '.kube',
  '.docker',
  '.git-credentials',
  '.npmrc',
  '.pypirc',
  '.netrc',
  '.bash_history',
  '.zsh_history',
])

const SENSITIVE_FILE_NAMES = new Set([
  'ai-settings.json',
  'markdown-settings.json',
  'app-settings.json',
  'genoffice-auth.json',
  'auth.json',
  'credentials.json',
  'secrets.json',
  'mcp-token',
  'known_hosts',
  'id_rsa',
  'id_ed25519',
  'id_ed25519_sk',
  'id_dsa',
  'id_ecdsa',
  'id_ecdsa_sk',
])

const SYSTEM_BLOCKED_PREFIXES =
  process.platform === 'win32'
    ? ['c:\\windows', 'c:\\programdata']
    : ['/etc', '/private/etc', '/system', '/library']

function normalizeForCompare(p: string): string {
  const norm = normalize(p)
  return process.platform === 'win32' || process.platform === 'darwin' ? norm.toLowerCase() : norm
}

function isInsideRoot(target: string, root: string): boolean {
  const normTarget = normalizeForCompare(target)
  const normRoot = normalizeForCompare(root)
  if (normTarget === normRoot) return true
  const prefix = normRoot.endsWith(sep) ? normRoot : `${normRoot}${sep}`
  return normTarget.startsWith(prefix)
}

function canonicalExistingPath(filePath: string): string {
  const resolved = resolve(filePath)
  try {
    return realpathSync(resolved)
  } catch {
    return resolved
  }
}

export interface SafeAttachmentPathOptions {
  /** Extra roots (such as app.getPath('userData'), app.getPath('appData')) to deny. */
  blockedRoots?: readonly string[]
  /** Explicit allowlist roots (e.g. app.getPath('temp')/genoffice-pasted) that bypass blockedRoots. */
  allowedRoots?: readonly string[]
}

/**
 * Guard against renderer-supplied attachment/source paths pointing at sensitive
 * app configuration (`ai-settings.json`, `.env`, `userData`/`appData`), OS
 * credential stores (`.ssh`, `.aws`, `.gnupg`), or system directories.
 */
export function isSafeAttachmentPath(
  filePath: unknown,
  opts: SafeAttachmentPathOptions = {},
): filePath is string {
  if (typeof filePath !== 'string' || !filePath || filePath.includes('\0')) return false
  if (!isAbsolute(filePath)) return false

  const candidates = [resolve(filePath), canonicalExistingPath(filePath)]
  for (const candidate of candidates) {
    if (
      opts.allowedRoots?.some(
        (root) => root && isInsideRoot(candidate, canonicalExistingPath(root)),
      )
    ) {
      continue
    }

    const segments = candidate.split(/[\\/]+/).filter(Boolean)
    for (const seg of segments) {
      const lower = seg.toLowerCase()
      if (SENSITIVE_DOT_NAMES.has(lower)) return false
      if (lower === '.env' || lower.startsWith('.env.')) return false
    }
    const base = segments[segments.length - 1]?.toLowerCase() ?? ''
    if (SENSITIVE_FILE_NAMES.has(base)) return false

    const home = homedir()
    const homeBlocked =
      process.platform === 'darwin'
        ? [
            resolve(home, 'Library', 'Application Support'),
            resolve(home, 'Library', 'Keychains'),
            resolve(home, 'Library', 'Preferences'),
          ]
        : process.platform === 'win32'
          ? [resolve(home, 'AppData', 'Roaming')]
          : [resolve(home, '.config')]

    for (const root of [...SYSTEM_BLOCKED_PREFIXES, ...homeBlocked, ...(opts.blockedRoots ?? [])]) {
      if (!root) continue
      const canonRoot = canonicalExistingPath(root)
      if (isInsideRoot(candidate, root) || isInsideRoot(candidate, canonRoot)) {
        return false
      }
    }
  }
  return true
}
