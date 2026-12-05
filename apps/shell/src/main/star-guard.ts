import { realpathSync, statSync } from 'node:fs'
import { isSafeAttachmentPath } from '@genoffice/electron-utils'
import { isUserVisibleFile, type FileTargetSources } from './file-targets'

const MAX_STAR_PATH_LEN = 4096

function safeRealpath(path: string): string | null {
  try {
    return realpathSync(path)
  } catch {
    return null
  }
}

/**
 * Validate a path before adding it to `starred.json`:
 * - Must pass `isUserVisibleFile` against non-starred sources (roots, recents, open tabs).
 * - Resolves symlinks via `realpathSync`, verifies it is an existing regular file.
 * - Re-checks `isUserVisibleFile` on the resolved realpath (blocks symlink escapes).
 * - Checks `isSafeAttachmentPath` to block `.env`, `.ssh`, `userData`, and config files.
 */
export function validateStarrablePath(
  rawPath: string,
  sources: FileTargetSources,
  userDataDir?: string,
): string | null {
  if (
    typeof rawPath !== 'string' ||
    rawPath.length === 0 ||
    rawPath.length > MAX_STAR_PATH_LEN ||
    rawPath.includes('\0')
  ) {
    return null
  }
  if (!isUserVisibleFile(rawPath, sources)) return null

  const realPath = safeRealpath(rawPath)
  if (!realPath) return null

  try {
    if (!statSync(realPath).isFile()) return null
  } catch {
    return null
  }

  if (!isSafeAttachmentPath(realPath, userDataDir ? { blockedRoots: [userDataDir] } : {})) {
    return null
  }

  const resolvedSources: FileTargetSources = {
    insideAnyRoot: (p) => sources.insideAnyRoot(p),
    trackedPaths: sources.trackedPaths.map((p) => safeRealpath(p) ?? p),
  }
  if (!isUserVisibleFile(realPath, resolvedSources)) return null

  return realPath
}

/**
 * Validate a `kb:read` target: must appear in `starredFiles` AND still pass
 * realpath/safety/user-visibility validation so a tampered `starred.json` or
 * post-star symlink swap cannot leak arbitrary files.
 */
export function validateKnowledgeReadPath(
  rawPath: string,
  starredFiles: readonly string[],
  sources: FileTargetSources,
  userDataDir?: string,
): string | null {
  if (typeof rawPath !== 'string' || rawPath.length === 0 || rawPath.includes('\0')) return null
  const realPath = validateStarrablePath(rawPath, sources, userDataDir)
  if (!realPath) return null
  const starredSet = new Set(starredFiles.flatMap((p) => [p, safeRealpath(p) ?? p]))
  if (!starredSet.has(rawPath) && !starredSet.has(realPath)) return null
  return realPath
}
