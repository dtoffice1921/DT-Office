import { execFileSync } from 'node:child_process'
import {
  closeSync,
  copyFileSync,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  rmSync,
} from 'node:fs'
import { homedir } from 'node:os'
import { basename, join, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

/**
 * Decode file paths coming from macOS open-file event, Finder, or external apps.
 * Handles file:// URIs, percent-encoded spaces (%20) and characters, and Unicode NFC normalization.
 */
export function decodeOpenFilePath(rawPath: string): string {
  if (!rawPath || typeof rawPath !== 'string') return ''
  let decoded = rawPath.trim()
  if (decoded.startsWith('file://')) {
    try {
      decoded = fileURLToPath(decoded)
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
    console.warn('[launch-paths] Failed to export attachment from Apple Notes:', err)
    return false
  }
}

/** Every extension the suite opens; also the contract the packaged file
 *  associations must advertise (tests/file-associations.test.ts), so a file
 *  the app accepts is one the OS can send it. */
export const LAUNCHABLE_EXTS = [
  'docx',
  'doc',
  'dot',
  'odt',
  'ott',
  'hwpx',
  'hwp',
  'xlsx',
  'xlsm',
  'xls',
  'csv',
  'tsv',
  'ods',
  'ots',
  'pptx',
  'odp',
  'otp',
  'pdf',
  'md',
  'markdown',
  'txt',
  'json',
  'html',
  'htm',
] as const

const SUPPORTED_LAUNCH_RE = new RegExp(`\\.(${LAUNCHABLE_EXTS.join('|')})$`, 'i')
const UNSUPPORTED_LAUNCH_RE = /\.(rtf|ppt|pps|xlsb|pages|key|numbers)$/i

interface LaunchPayload {
  launchPaths?: unknown
  launchPath?: unknown
}

function payloadLaunchPaths(additionalData: unknown): string[] {
  if (!additionalData || typeof additionalData !== 'object') return []
  const data = additionalData as LaunchPayload
  const paths = Array.isArray(data.launchPaths)
    ? data.launchPaths.filter((path): path is string => typeof path === 'string' && path.length > 0)
    : []
  if (typeof data.launchPath === 'string' && data.launchPath.length > 0) paths.push(data.launchPath)
  return paths
}

export function collectLaunchPaths(
  argv: readonly string[],
  additionalData?: unknown,
  exists: (path: string) => boolean = existsSync,
): string[] {
  const normalizedArgv = argv.map(decodeOpenFilePath)
  const supported = normalizedArgv.filter((path) => SUPPORTED_LAUNCH_RE.test(path) && exists(path))
  const payload = payloadLaunchPaths(additionalData).map(decodeOpenFilePath)
  const fallback =
    supported.length === 0 && payload.length === 0
      ? normalizedArgv.find((path) => UNSUPPORTED_LAUNCH_RE.test(path) && exists(path))
      : undefined
  return [...new Set([...supported, ...payload, ...(fallback ? [fallback] : [])])]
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
        console.error('[launch-paths] Apple Notes export attempt failed:', err)
      }
    }

    // If source file is directly readable, copy to persistent external cache
    if (isReadableFile(decoded)) {
      try {
        mkdirSync(cacheDir, { recursive: true })
        copyFileSync(decoded, target)
        return target
      } catch (err) {
        console.error('[launch-paths] Failed to preserve temp file:', err)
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
