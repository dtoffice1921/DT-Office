import { lstatSync, realpathSync } from 'node:fs'
import { isAbsolute, join } from 'node:path'

/** Only the active profile's own .env may be read or migrated. */
export function appEnvPath(
  userData: string,
  candidate = join(userData, '.env'),
): string | undefined {
  if (!isAbsolute(userData) || candidate !== join(userData, '.env')) return
  try {
    if (!lstatSync(userData).isDirectory()) return
    const file = lstatSync(candidate)
    if (!file.isFile() || file.nlink !== 1) return
    if (realpathSync(candidate) !== join(realpathSync(userData), '.env')) return
    return candidate
  } catch {
    return
  }
}
