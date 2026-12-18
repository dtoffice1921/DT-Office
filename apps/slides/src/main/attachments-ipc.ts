/**
 * Chat attachment IPC for the slides main process, extracted from
 * slides-main.ts: local files are validated/parsed here and fed to the agent
 * (copied from the apps/docs docs-main attachment chain). Channels get the
 * slides: prefix because the shell already registers the global files:*
 * channels via docs.
 */
import { app, dialog, ipcMain as electronIpcMain } from 'electron'
import { mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { basename, join, resolve } from 'node:path'
import {
  guardedIpcMain,
  assertTrustedIpcSender,
  isSafeAttachmentPath,
  showOpenDialogWithMemory,
} from '@dtoffice/electron-utils'
import { parseFileToText } from '@dtoffice/file-parse'
import type {
  AttachmentAddResult,
  AttachmentImageResult,
  AttachmentMeta,
  AttachmentReadResult,
} from '../shared/ipc'
import { ATTACHMENT_IMAGE_EXTS } from '../shared/ipc'
import { tm } from './i18n-main'
import { dialogParent } from './session-state'

const ipcMain = guardedIpcMain(electronIpcMain, {
  isPackaged: () => app.isPackaged,
})

const ATTACHMENT_MAX_BYTES = 50 * 1024 * 1024
/** Plain-text extensions, read as UTF-8 */
const ATTACHMENT_TEXT_EXTS = new Set([
  'txt',
  'md',
  'markdown',
  'csv',
  'tsv',
  'json',
  'yaml',
  'yml',
  'xml',
  'html',
  'htm',
  'log',
  'js',
  'ts',
  'tsx',
  'jsx',
  'py',
  'java',
  'c',
  'h',
  'cpp',
  'go',
  'rs',
  'rb',
  'sh',
  'sql',
  'css',
])
/** office/pdf formats extract text via @dtoffice/file-parse; images skip text extraction and go multimodal (slides:files-read-image) */
const ATTACHMENT_EXTS = new Set([
  ...ATTACHMENT_TEXT_EXTS,
  'doc',
  'docx',
  'pdf',
  'pptx',
  'ppt',
  'xlsx',
  'xlsm',
  'xls',
  ...ATTACHMENT_IMAGE_EXTS,
])

const ATTACHMENT_IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
}
/** Multimodal cap per image attachment (prevents context blowup) */
const ATTACHMENT_IMAGE_MAX_BYTES = 5 * 1024 * 1024

/** Extracted-text cache keyed by path; invalidated when mtime+size change */
const attachmentTextCache = new Map<string, { stamp: string; text: string }>()

function statAttachment(filePath: string): { meta?: AttachmentMeta; error?: string } {
  const name = basename(filePath)
  const ext = name.split('.').pop()?.toLowerCase() ?? ''
  if (!ATTACHMENT_EXTS.has(ext)) return { error: `${name}: ${tm('errUnsupportedExt', { ext })}` }
  if (
    !isSafeAttachmentPath(filePath, {
      blockedRoots: [app.getPath('userData'), app.getPath('appData')],
      allowedRoots: [join(app.getPath('temp'), 'genoffice-pasted')],
    })
  ) {
    return { error: `${name}: ${tm('errUnreadable')}` }
  }
  try {
    const stat = statSync(filePath)
    if (!stat.isFile()) return { error: `${name}: ${tm('errNotFile')}` }
    if (stat.size > ATTACHMENT_MAX_BYTES) {
      return {
        error: `${name}: ${tm('errTooLarge', { mb: Math.round(ATTACHMENT_MAX_BYTES / 1024 / 1024) })}`,
      }
    }
    if (ATTACHMENT_IMAGE_EXTS.has(ext) && stat.size > ATTACHMENT_IMAGE_MAX_BYTES) {
      return { error: `${name}: ${tm('errImageTooLarge')}` }
    }
    return { meta: { path: filePath, name, ext, sizeBytes: stat.size } }
  } catch {
    return { error: `${name}: ${tm('errUnreadable')}` }
  }
}

function collectAttachments(paths: string[]): AttachmentAddResult {
  const accepted: AttachmentMeta[] = []
  const rejected: string[] = []
  for (const p of paths) {
    const { meta, error } = statAttachment(p)
    if (meta) accepted.push(meta)
    else if (error) rejected.push(error)
  }
  return { accepted, rejected }
}

/** Save clipboard-pasted image bytes to a temp file (screenshots/bitmaps without a local path) */
let pastedImageSeq = 0
function savePastedImage(
  data: unknown,
  ext: unknown,
): { path: string } | { error: 'too-large' | 'invalid' } {
  const cleanExt = typeof ext === 'string' ? ext.toLowerCase() : ''
  if (!ATTACHMENT_IMAGE_EXTS.has(cleanExt)) return { error: 'invalid' }
  const bytes =
    data instanceof ArrayBuffer
      ? Buffer.from(data)
      : ArrayBuffer.isView(data)
        ? Buffer.from(data.buffer, data.byteOffset, data.byteLength)
        : null
  if (!bytes || bytes.byteLength === 0) return { error: 'invalid' }
  // Renderer-driven clipboard bytes hit the temp disk: enforce the same 5MB
  // image cap as file attachments so pastes cannot fill the disk.
  if (bytes.byteLength > ATTACHMENT_IMAGE_MAX_BYTES) return { error: 'too-large' }
  const dir = join(app.getPath('temp'), 'genoffice-pasted')
  mkdirSync(dir, { recursive: true })
  const stamp = new Date().toISOString().slice(0, 19).replace(/[-:]/g, '').replace('T', '-')
  const filePath = join(dir, `pasted-${stamp}-${++pastedImageSeq}.${cleanExt}`)
  writeFileSync(filePath, bytes)
  return { path: filePath }
}

/** Extract attachment text via @dtoffice/file-parse (docx/pdf/pptx/xlsx/plain text) */
async function extractAttachmentText(filePath: string): Promise<string> {
  const stat = statSync(filePath)
  const stamp = `${stat.mtimeMs}:${stat.size}`
  const cached = attachmentTextCache.get(filePath)
  if (cached && cached.stamp === stamp) return cached.text
  if (stat.size > ATTACHMENT_MAX_BYTES) throw new Error(tm('errFileTooLarge'))
  const parsed = await parseFileToText(filePath)
  if (!parsed.ok || parsed.kind !== 'text' || parsed.text == null) {
    throw new Error(parsed.error ?? tm('errParseFailed'))
  }
  attachmentTextCache.set(filePath, { stamp, text: parsed.text })
  // Bounded cache (keeping a few recent files is enough)
  if (attachmentTextCache.size > 8) {
    const oldest = attachmentTextCache.keys().next().value
    if (oldest) attachmentTextCache.delete(oldest)
  }
  return parsed.text
}

const authorizedAttachmentPaths = new Map<number, Set<string>>()

function grantAttachmentPaths(
  sender: Electron.WebContents | undefined | null,
  res: AttachmentAddResult,
): AttachmentAddResult {
  if (res.accepted.length === 0) return res
  const senderId = sender?.id
  if (typeof senderId !== 'number' || typeof sender?.once !== 'function') {
    return {
      accepted: [],
      rejected: [
        ...res.rejected,
        ...res.accepted.map((item) => `${item.name}: ${tm('errUnreadable')}`),
      ],
    }
  }
  let set = authorizedAttachmentPaths.get(senderId)
  if (!set) {
    set = new Set<string>()
    authorizedAttachmentPaths.set(senderId, set)
    sender.once('destroyed', () => authorizedAttachmentPaths.delete(senderId))
  }
  for (const item of res.accepted) set.add(resolve(item.path))
  return res
}

function isAuthorizedAttachmentPath(wcId: number, filePath: unknown): filePath is string {
  if (typeof filePath !== 'string' || !filePath || filePath.includes('\0')) return false
  return (
    authorizedAttachmentPaths.get(wcId)?.has(resolve(filePath)) === true &&
    isSafeAttachmentPath(filePath, {
      blockedRoots: [app.getPath('userData'), app.getPath('appData')],
      allowedRoots: [join(app.getPath('temp'), 'genoffice-pasted')],
    })
  )
}

const handleChannel: typeof ipcMain.handle = (channel, listener) => {
  ipcMain.removeHandler?.(channel)
  ipcMain.handle(channel, listener)
}

/** Register the slides:files-* attachment channels (called from registerSlidesIpc). */
export function registerAttachmentIpc(): void {
  handleChannel('slides:files-pick', async (event): Promise<AttachmentAddResult | null> => {
    const parent = dialogParent()
    const options = {
      title: tm('dlgAddAttachment'),
      filters: [
        { name: tm('filterSupported'), extensions: [...ATTACHMENT_EXTS] },
        { name: tm('filterAll'), extensions: ['*'] },
      ],
      properties: ['openFile' as const, 'multiSelections' as const],
    }
    const r = await showOpenDialogWithMemory(dialog, parent, options)
    if (r.canceled || r.filePaths.length === 0) return null
    return grantAttachmentPaths(event.sender, collectAttachments(r.filePaths))
  })

  handleChannel('slides:files-add', (event, paths: string[]) => {
    assertTrustedIpcSender(event, { isDev: !app.isPackaged })
    const cleanPaths = Array.isArray(paths)
      ? paths.filter((p): p is string => typeof p === 'string').slice(0, 50)
      : []
    return grantAttachmentPaths(event.sender, collectAttachments(cleanPaths))
  })

  handleChannel(
    'slides:files-read',
    async (
      event,
      filePath: string,
      offset: number,
      maxChars: number,
    ): Promise<AttachmentReadResult> => {
      if (!isAuthorizedAttachmentPath(event.sender.id, filePath)) {
        return { ok: false, error: tm('errUnreadable') }
      }
      const resolvedPath = resolve(filePath)
      const name = basename(resolvedPath)
      const ext = name.split('.').pop()?.toLowerCase() ?? ''
      if (!ATTACHMENT_EXTS.has(ext)) return { ok: false, error: tm('errUnsupportedExt', { ext }) }
      if (ATTACHMENT_IMAGE_EXTS.has(ext)) {
        return { ok: false, error: tm('errImageNoText') }
      }
      try {
        const text = await extractAttachmentText(resolvedPath)
        const start = Math.max(0, Math.floor(offset) || 0)
        const size = Math.min(Math.max(1, Math.floor(maxChars) || 1), 48_000)
        return {
          ok: true,
          name,
          totalChars: text.length,
          offset: start,
          text: text.slice(start, start + size),
        }
      } catch (e) {
        return { ok: false, error: e instanceof Error ? e.message : String(e) }
      }
    },
  )

  // Image attachments read raw bytes -> base64; AiPanel puts them into the user message's images for multimodal
  handleChannel('slides:files-read-image', (event, filePath: string): AttachmentImageResult => {
    if (!isAuthorizedAttachmentPath(event.sender.id, filePath)) {
      return { ok: false, error: tm('errUnreadable') }
    }
    const resolvedPath = resolve(filePath)
    const name = basename(resolvedPath)
    const ext = name.split('.').pop()?.toLowerCase() ?? ''
    const mime = ATTACHMENT_IMAGE_MIME[ext]
    if (!mime) return { ok: false, error: `${name}: ${tm('errNotImage')}` }
    try {
      const stat = statSync(resolvedPath)
      if (stat.size > ATTACHMENT_IMAGE_MAX_BYTES) {
        return { ok: false, error: `${name}: ${tm('errImageTooLarge')}` }
      }
      return { ok: true, base64: readFileSync(resolvedPath).toString('base64'), mime }
    } catch {
      return { ok: false, error: `${name}: ${tm('errUnreadable')}` }
    }
  })

  // Clipboard-pasted images (screenshots and other bitmaps without a local path): saved to a temp file then take the regular attachment chain
  handleChannel(
    'slides:files-add-pasted-image',
    (event, data: unknown, ext: unknown): AttachmentAddResult => {
      const saved = savePastedImage(data, ext)
      if ('error' in saved) {
        return {
          accepted: [],
          rejected: [saved.error === 'too-large' ? tm('errImageTooLarge') : tm('errNotImage')],
        }
      }
      return grantAttachmentPaths(event.sender, collectAttachments([saved.path]))
    },
  )
}
