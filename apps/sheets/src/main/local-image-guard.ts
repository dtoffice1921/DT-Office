import { closeSync, openSync, readSync, realpathSync, statSync } from 'node:fs'
import { extname, isAbsolute, join, resolve, sep } from 'node:path'
import { isSafeAttachmentPath } from '@dtoffice/electron-utils'

export const MAX_LOCAL_IMAGE_BYTES = 20 * 1024 * 1024
const ALLOWED_IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.gif'])

function hasAllowedImageMagicBytes(filePath: string): boolean {
  let fd: number | null = null
  try {
    fd = openSync(filePath, 'r')
    const buf = Buffer.alloc(12)
    const n = readSync(fd, buf, 0, 12, 0)
    if (n < 3) return false
    if (
      n >= 8 &&
      buf[0] === 0x89 &&
      buf[1] === 0x50 &&
      buf[2] === 0x4e &&
      buf[3] === 0x47 &&
      buf[4] === 0x0d &&
      buf[5] === 0x0a &&
      buf[6] === 0x1a &&
      buf[7] === 0x0a
    ) {
      return true
    }
    if (buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) {
      return true
    }
    if (n >= 6) {
      const hdr = buf.subarray(0, 6).toString('latin1')
      if (hdr === 'GIF87a' || hdr === 'GIF89a') return true
    }
    return false
  } catch {
    return false
  } finally {
    if (fd !== null) {
      try {
        closeSync(fd)
      } catch {}
    }
  }
}

export interface LocalImageGuardOptions {
  homeDir: string
  allowedRoots: readonly string[]
  authorizedPaths?: ReadonlySet<string> | undefined
  userDataDir?: string | undefined
}

export type LocalImageValidationResult =
  | { ok: true; realPath: string }
  | { ok: false; reason: 'not-absolute' | 'not-found' | 'too-large' | 'forbidden' | 'bad-type' }

function safeRealpath(path: string): string | null {
  try {
    return realpathSync(path)
  } catch {
    return null
  }
}

function isContainedInRoot(realPath: string, root: string): boolean {
  const realRoot = safeRealpath(root)
  if (!realRoot) return false
  const prefix = realRoot.endsWith(sep) ? realRoot : `${realRoot}${sep}`
  return realPath === realRoot || realPath.startsWith(prefix)
}

/**
 * Validate a local image path for Sheets `readLocalImage`:
 * - Expands `~/` against `homeDir`, rejects non-absolute and NUL-byte paths.
 * - Resolves symlinks via `realpathSync` and enforces `<= 20 MB` regular file.
 * - Enforces `isSafeAttachmentPath` (blocks `.ssh`, `userData`, `.env`, etc.).
 * - Requires either an explicit file-picker grant or containment inside an
 *   allowed directory (open workbook folder, user media folders, or temp images).
 * - Requires both an image file extension (`.png`/`.jpg`/`.jpeg`/`.gif`) and
 *   matching magic bytes so non-image files in Documents/Desktop cannot be read.
 */
export function validateLocalImagePath(
  rawPath: string,
  options: LocalImageGuardOptions,
): LocalImageValidationResult {
  if (!rawPath || rawPath.includes('\0')) {
    return { ok: false, reason: 'not-absolute' }
  }
  const expanded = rawPath.startsWith('~/') ? join(options.homeDir, rawPath.slice(2)) : rawPath
  if (!isAbsolute(expanded)) {
    return { ok: false, reason: 'not-absolute' }
  }

  const realPath = safeRealpath(expanded)
  if (!realPath) {
    return { ok: false, reason: 'not-found' }
  }

  let info
  try {
    info = statSync(realPath)
  } catch {
    return { ok: false, reason: 'not-found' }
  }
  if (!info.isFile()) {
    return { ok: false, reason: 'not-found' }
  }
  if (info.size > MAX_LOCAL_IMAGE_BYTES) {
    return { ok: false, reason: 'too-large' }
  }

  if (
    !isSafeAttachmentPath(
      realPath,
      options.userDataDir ? { blockedRoots: [options.userDataDir] } : {},
    )
  ) {
    return { ok: false, reason: 'forbidden' }
  }

  const picked =
    options.authorizedPaths?.has(realPath) === true ||
    options.authorizedPaths?.has(resolve(expanded)) === true
  const inAllowedRoot = options.allowedRoots.some((root) => isContainedInRoot(realPath, root))

  if (!picked && !inAllowedRoot) {
    return { ok: false, reason: 'forbidden' }
  }

  if (
    !ALLOWED_IMAGE_EXTS.has(extname(realPath).toLowerCase()) ||
    !hasAllowedImageMagicBytes(realPath)
  ) {
    return { ok: false, reason: 'bad-type' }
  }

  return { ok: true, realPath }
}
