import { execFileSync } from 'node:child_process'
import { closeSync, copyFileSync, mkdirSync, openSync, readFileSync, rmSync } from 'node:fs'
import { homedir } from 'node:os'
import { basename, join, resolve, sep } from 'node:path'

/**
 * The documents the Docs app opens. `.odt`/`.ott`, legacy Word `.doc`/`.dot`
 * and `.hwp`/`.hwpx` arrive through the import filter, which converts a copy —
 * the same route the shell takes — so the standalone argv route, the
 * external-open guard and the open dialog's picker filter all read this one
 * list instead of drifting apart.
 */

export const OPENABLE_DOC_EXTENSIONS = ['docx', 'odt', 'ott', 'doc', 'dot', 'hwpx', 'hwp'] as const

const OPENABLE_DOC_PATTERN = new RegExp(`\\.(${OPENABLE_DOC_EXTENSIONS.join('|')})$`, 'i')

/**
 * Decode file paths coming from macOS open-file event, Finder, or external apps.
 * Handles file:// URIs, percent-encoded spaces (%20) and characters, and Unicode NFC normalization.
 */
export function decodeOpenFilePath(rawPath: string): string {
  if (!rawPath || typeof rawPath !== 'string') return ''
  let decoded = rawPath.trim()
  if (decoded.startsWith('file://')) {
    try {
      decoded = new URL(decoded).pathname
    } catch {
      decoded = decoded.replace(/^file:\/\//, '')
    }
  }
  try {
    decoded = decodeURIComponent(decoded)
  } catch {
    // ignore malformed URI encoding errors
  }
  return decoded.normalize('NFC')
}

export function isOpenableDocPath(path: string): boolean {
  return OPENABLE_DOC_PATTERN.test(decodeOpenFilePath(path).trim())
}

/** Which import filter converts a non-native openable document. */
export type DocImportKind = 'odf' | 'word97' | 'hwp'

/**
 * The import filter an openable document needs: legacy Word 97-2003
 * `.doc`/`.dot` through doc2docx, ODF text through odf2ooxml; native
 * `.docx` returns null (no conversion on open).
 */
export function docImportKindForPath(path: string): DocImportKind | null {
  const extension = decodeOpenFilePath(path)
    .trim()
    .toLowerCase()
    .match(/\.([a-z0-9]+)$/)?.[1]
  if (extension === 'odt' || extension === 'ott') return 'odf'
  if (extension === 'doc' || extension === 'dot') return 'word97'
  if (extension === 'hwp' || extension === 'hwpx') return 'hwp'
  return null
}

export function findOpenableDocPath(argv: readonly string[]): string | null {
  for (const arg of argv) {
    const value = decodeOpenFilePath(arg).trim()
    if (value.length > 0 && !value.startsWith('-') && isOpenableDocPath(value)) {
      return value
    }
  }
  return null
}

/** Check if a file exists AND can actually be opened for reading (guards against macOS TCC EPERM) */
export function isReadableFile(filePath: string): boolean {
  if (!filePath || typeof filePath !== 'string') return false
  try {
    const fd = openSync(filePath, 'r')
    closeSync(fd)
    return true
  } catch {
    return false
  }
}

/**
 * On macOS, attachments inside Apple Notes (group.com.apple.notes) are protected by TCC.
 * Standard POSIX open throws EPERM, but AppleScript talking to Notes.app can export the
 * attachment into a readable destination.
 */
function hasControlOrSeparator(s: string): boolean {
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i)
    if (code < 0x20 || code === 0x7f || s[i] === '/' || s[i] === '\\') return true
  }
  return false
}

function isValidAppleNotesAttachmentName(fileName: string): boolean {
  if (!fileName || typeof fileName !== 'string') return false
  if (fileName.startsWith('-')) return false
  if (hasControlOrSeparator(fileName)) return false
  return fileName !== '.' && fileName !== '..'
}

export function isAppleNotesAttachmentPath(decodedPath: string): boolean {
  if (!decodedPath || typeof decodedPath !== 'string') return false
  const notesRoot = resolve(homedir(), 'Library', 'Group Containers', 'group.com.apple.notes')
  const resolved = resolve(decodedPath)
  const prefix = notesRoot.endsWith(sep) ? notesRoot : `${notesRoot}${sep}`
  return resolved.startsWith(prefix)
}

export function exportAttachmentFromAppleNotes(
  fileName: string,
  targetPath: string,
  execFn: typeof execFileSync = execFileSync,
): boolean {
  if (process.platform !== 'darwin' || !targetPath) return false
  if (!isValidAppleNotesAttachmentName(fileName)) return false
  try {
    try {
      rmSync(targetPath, { force: true })
    } catch {
      // ignore
    }
    const script = `
      on run argv
        set docName to item 1 of argv
        set destPath to item 2 of argv
        tell application "Notes"
          set atts to (every attachment whose name is docName)
          if (count of atts) is 0 then
            set atts to (every attachment whose name contains docName)
          end if
          if (count of atts) > 0 then
            set a to item 1 of atts
            save a in POSIX file destPath
            return "OK"
          end if
        end tell
        return "NOT_FOUND"
      end run
    `
    const result = String(
      execFn('osascript', ['-e', script, '--', fileName, targetPath], {
        encoding: 'utf-8',
        timeout: 5000,
        stdio: ['ignore', 'pipe', 'ignore'],
      }),
    ).trim()
    return result === 'OK' && isReadableFile(targetPath)
  } catch (err) {
    console.warn('[open-file] Failed to export attachment from Apple Notes:', err)
    return false
  }
}

/** Check if a path is located in an ephemeral system temp or app cache folder */
export function isTemporaryOrCachePath(p: string): boolean {
  if (!p || typeof p !== 'string') return false
  const norm = p.replace(/\\/g, '/')
  return (
    norm.includes('/var/folders/') ||
    norm.includes('/private/var/folders/') ||
    norm.startsWith('/tmp/') ||
    norm.startsWith('/private/tmp/') ||
    norm.includes('/Library/Caches/') ||
    norm.includes('/AppData/Local/Temp/') ||
    norm.includes('/TemporaryItems/') ||
    norm.includes('group.com.apple.notes') ||
    norm.includes('/Library/Group Containers/')
  )
}

/**
 * Immediately copies an ephemeral temp/cache file (from Gemini, Notes, Mail, browser)
 * into persistent external-cache before the sending app purges its temp folder.
 */
export function preserveTempOrCacheFile(filePath: string, userDataDir?: string): string {
  if (!filePath) return filePath
  const decoded = decodeOpenFilePath(filePath)
  if (!decoded) return decoded

  const fileName = basename(decoded).normalize('NFC')
  const isAppleNotes = isAppleNotesAttachmentPath(decoded)
  if (
    (process.env.DTOFFICE_SKIP_EXTERNAL_CACHE ?? process.env.GENOFFICE_SKIP_EXTERNAL_CACHE) ===
      '1' &&
    !isAppleNotes &&
    isReadableFile(decoded)
  ) {
    return decoded
  }
  const isTemp = isTemporaryOrCachePath(decoded) || isAppleNotes

  if (userDataDir && isTemp) {
    const cacheDir = join(userDataDir, 'external-cache')
    const target = join(cacheDir, fileName)

    // For Apple Notes attachments (or unreadable container paths on macOS), try osascript export
    if (isAppleNotes && !isReadableFile(decoded)) {
      try {
        mkdirSync(cacheDir, { recursive: true })
        if (exportAttachmentFromAppleNotes(fileName, target)) {
          return target
        }
      } catch (err) {
        console.error('[open-file] Apple Notes export attempt failed:', err)
      }
    }

    // If source file is directly readable, copy to persistent external cache
    if (isReadableFile(decoded)) {
      try {
        mkdirSync(cacheDir, { recursive: true })
        copyFileSync(decoded, target)
        return target
      } catch (err) {
        console.error('[open-file] Failed to preserve temp file:', err)
      }
    } else if (isReadableFile(target)) {
      return target
    }
  }

  // If already readable directly, return decoded
  if (isReadableFile(decoded)) {
    return decoded
  }

  // If the path is unreadable or missing, check fallback locations by basename
  const fallback = resolveMissingDocFile(decoded, userDataDir)
  if (fallback && isReadableFile(fallback)) return fallback

  // Last attempt for Apple Notes if fallback didn't resolve to a readable file
  if (isAppleNotes && userDataDir) {
    const cacheDir = join(userDataDir, 'external-cache')
    const target = join(cacheDir, fileName)
    try {
      mkdirSync(cacheDir, { recursive: true })
      if (exportAttachmentFromAppleNotes(fileName, target)) {
        return target
      }
    } catch {
      // ignore
    }
  }

  return decoded
}

/**
 * Searches for a missing document by filename across external cache,
 * recent documents list, Downloads, Documents, and Desktop.
 */
export function resolveMissingDocFile(filePath: string, userDataDir?: string): string | null {
  const fileName = basename(filePath).normalize('NFC')
  if (!fileName) return null

  // 1. Check external-cache
  if (userDataDir) {
    const cached = join(userDataDir, 'external-cache', fileName)
    if (isReadableFile(cached)) return cached

    // 2. Check recent.json where any real past location was recorded
    try {
      const recentPath = join(userDataDir, 'recent.json')
      if (isReadableFile(recentPath)) {
        const list = JSON.parse(readFileSync(recentPath, 'utf-8'))
        if (Array.isArray(list)) {
          for (const item of list) {
            if (
              typeof item === 'string' &&
              basename(item).normalize('NFC') === fileName &&
              !item.includes('group.com.apple.notes') &&
              isReadableFile(item)
            ) {
              return item
            }
          }
        }
      }
    } catch {
      // ignore json read errors
    }
  }

  // 3. Check standard user directories (Downloads, Documents, Desktop)
  const home = process.env.HOME || homedir()
  if (home) {
    const candidates = [
      join(home, 'Downloads', fileName),
      join(home, 'Documents', fileName),
      join(home, 'Desktop', fileName),
    ]
    for (const cand of candidates) {
      if (isReadableFile(cand)) return cand
    }
  }

  return null
}
