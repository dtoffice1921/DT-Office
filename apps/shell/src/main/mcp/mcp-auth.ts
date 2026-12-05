import { randomBytes, timingSafeEqual } from 'node:crypto'
import { chmodSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { dirname } from 'node:path'

const TOKEN_RE = /^[a-f0-9]{32,}$/i

/**
 * Load an existing MCP Bearer token from a `0600` file, or generate and
 * persist a fresh 256-bit random hex token if absent/corrupt.
 */
export function loadOrCreateMcpToken(tokenFilePath: string): string {
  if (existsSync(tokenFilePath)) {
    try {
      const existing = readFileSync(tokenFilePath, 'utf8').trim()
      if (TOKEN_RE.test(existing)) {
        if (process.platform !== 'win32') {
          try {
            chmodSync(tokenFilePath, 0o600)
          } catch {
            // best-effort permission tightening
          }
        }
        return existing
      }
    } catch {
      // regenerate below if unreadable
    }
  }
  const token = randomBytes(32).toString('hex')
  mkdirSync(dirname(tokenFilePath), { recursive: true })
  writeFileSync(tokenFilePath, `${token}\n`, { encoding: 'utf8', mode: 0o600 })
  if (process.platform !== 'win32') {
    try {
      chmodSync(tokenFilePath, 0o600)
    } catch {
      // best-effort permission tightening
    }
  }
  return token
}

/**
 * Constant-time check for an `Authorization: Bearer <token>` request header.
 */
export function verifyBearerToken(
  authorizationHeader: string | string[] | undefined,
  expectedToken: string,
): boolean {
  if (!expectedToken) return false
  const raw = Array.isArray(authorizationHeader)
    ? authorizationHeader.length === 1
      ? authorizationHeader[0]
      : undefined
    : authorizationHeader
  if (typeof raw !== 'string') return false
  const match = raw.match(/^\s*Bearer\s+(\S+)\s*$/i)
  if (!match) return false
  const given = Buffer.from(match[1] ?? '', 'utf8')
  const expected = Buffer.from(expectedToken, 'utf8')
  return given.length === expected.length && timingSafeEqual(given, expected)
}
