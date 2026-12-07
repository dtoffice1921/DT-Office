import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { open, stat } from 'node:fs/promises'
import { promisify } from 'node:util'
import { inflateRaw } from 'node:zlib'
import { app, protocol } from 'electron'
import { DOCX_MEDIA_SCHEME_PRIVILEGE, resolveMediaCorsHeaders } from '@dtoffice/electron-utils'
import { takeHandoff } from './byte-handoff'
import {
  LAZY_MEDIA_SCHEME,
  isLazyMediaPart,
  parseLazyMediaUrl,
} from '@dtoffice/docx-engine/lazy-media'
import {
  bufferSource,
  lazyMediaHashesIn,
  materializeDocx,
  openZipFile,
  readZipEntries,
  slimDocx,
  type ZipEntry,
  type ZipFile,
} from '@dtoffice/docx-engine/zip-splice'

/** documents carrying at least this much browser-decodable media open lazily:
 *  below it the pictures ride along as data URLs (a copy in the model, the DOM
 *  and the undo history each) — cheap enough for a screenshot or two, not for
 *  a photo-heavy report */
const LAZY_MEDIA_MIN_BYTES = 1024 * 1024
const MAX_LAZY_MEDIA_ENTRY_BYTES = 128 * 1024 * 1024
const MAX_FALLBACK_PATHS = 16

const inflateRawAsync = promisify(inflateRaw)

interface Source {
  path: string
  fallbackPaths?: Set<string>
  table?: { size: number; mtimeMs: number; entries: Map<string, ZipEntry> }
  /** the plain document once the file on disk is encrypted and cannot be served */
  bytes?: Buffer
  /** entry table parsed from exactly `bytes` (identity-checked, never the file's) */
  memTable?: { bytes: Buffer; entries: Map<string, ZipEntry> }
}

/** original-file sha256 → per-tab (wcId) media source so Save As on one tab never clobbers another */
const sources = new Map<string, Map<number, Source>>()

const MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
}

function sha256File(path: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const hash = createHash('sha256')
    createReadStream(path)
      .on('error', reject)
      .on('data', (chunk) => hash.update(chunk))
      .on('end', () => resolve(hash.digest('hex')))
  })
}

function registerSource(hash: string, path: string, wcId: number): void {
  let byOwner = sources.get(hash)
  if (!byOwner) {
    byOwner = new Map()
    sources.set(hash, byOwner)
  }
  const source = byOwner.get(wcId)
  if (source) {
    if (source.path !== path) {
      source.fallbackPaths ??= new Set()
      if (source.fallbackPaths.size >= MAX_FALLBACK_PATHS) {
        const oldest = source.fallbackPaths.values().next().value
        if (oldest !== undefined) source.fallbackPaths.delete(oldest)
      }
      source.fallbackPaths.add(source.path)
      source.table = undefined
    }
    source.path = path
  } else {
    byOwner.set(wcId, { path })
  }
}

/**
 * The document with its pictures replaced by placeholders, or null when the
 * file should be read whole (small media, encrypted container, odd zip).
 */
export async function openLazyDocx(
  filePath: string,
  wcId: number,
): Promise<{ bytes: Buffer; hash: string } | null> {
  let zip: ZipFile
  try {
    zip = await openZipFile(filePath)
  } catch {
    return null
  }
  try {
    let media = 0
    for (const e of zip.entries.values()) if (isLazyMediaPart(e.name)) media += e.usize
    if (media < LAZY_MEDIA_MIN_BYTES) return null
    const hash = await sha256File(filePath)
    const slim = await slimDocx(zip, hash, LAZY_MEDIA_MIN_BYTES)
    if (!slim) return null
    registerSource(hash, filePath, wcId)
    return { bytes: slim.bytes, hash }
  } catch {
    return null
  } finally {
    await zip.close()
  }
}

/** a recovery copy names the hash its placeholders were cut under; the
 *  on-disk file still holds those parts by name */
export async function adoptLazyMediaHashes(
  bytes: Buffer,
  filePath: string,
  wcId: number,
): Promise<void> {
  try {
    for (const hash of await lazyMediaHashesIn(bytes)) registerSource(hash, filePath, wcId)
  } catch {
    /* not a plain zip: nothing lazy in it */
  }
}

/** the file behind these pictures moved on disk: keep serving them from the new path */
export function moveLazyMediaSource(oldPath: string, newPath: string): void {
  for (const byOwner of sources.values()) {
    for (const source of byOwner.values()) {
      if (source.path !== oldPath) continue
      source.path = newPath
      source.table = undefined
    }
  }
}

export function forgetLazyMediaOwner(wcId: number): void {
  for (const [hash, byOwner] of sources) {
    byOwner.delete(wcId)
    if (byOwner.size === 0) sources.delete(hash)
  }
}

async function entriesOfPath(path: string): Promise<Map<string, ZipEntry> | null> {
  const st = await stat(path).catch(() => null)
  if (!st) return null
  const zip = await openZipFile(path)
  try {
    return zip.entries
  } finally {
    await zip.close()
  }
}

async function entriesOf(source: Source): Promise<Map<string, ZipEntry> | null> {
  const st = await stat(source.path).catch(() => null)
  if (!st) return null
  if (source.table && source.table.size === st.size && source.table.mtimeMs === st.mtimeMs) {
    return source.table.entries
  }
  const zip = await openZipFile(source.path)
  try {
    // an encrypted save may have switched the source to memory meanwhile
    if (!source.bytes) source.table = { size: st.size, mtimeMs: st.mtimeMs, entries: zip.entries }
    return zip.entries
  } finally {
    await zip.close()
  }
}

async function readRange(path: string, offset: number, length: number): Promise<Buffer> {
  if (!Number.isSafeInteger(length) || length < 0 || length > MAX_LAZY_MEDIA_ENTRY_BYTES) {
    throw new Error(`lazy media: invalid entry length ${length}`)
  }
  const fh = await open(path, 'r')
  try {
    const buf = Buffer.alloc(length)
    let done = 0
    while (done < length) {
      const { bytesRead } = await fh.read(buf, done, length - done, offset + done)
      if (bytesRead === 0) throw new Error('lazy media: source file truncated')
      done += bytesRead
    }
    return buf
  } finally {
    await fh.close()
  }
}

async function sourceZipFromEntry(source: Source): Promise<ZipFile | null> {
  if (source.bytes) {
    const bytes = source.bytes
    const src = bufferSource(bytes)
    let mem = source.memTable
    if (!mem || mem.bytes !== bytes) {
      const entries = new Map<string, ZipEntry>()
      for (const e of await readZipEntries(src)) entries.set(e.name, e)
      source.memTable = mem = { bytes, entries }
    }
    return { ...src, entries: mem.entries, close: async () => {} }
  }
  const entries = await entriesOf(source)
  if (!entries) return null
  const size = source.table?.size ?? (await stat(source.path)).size
  return {
    size,
    entries,
    read: (offset, length) => {
      // the file's offsets mean nothing once the source moved to memory
      if (source.bytes) throw new Error('lazy media source replaced during read')
      return readRange(source.path, offset, length)
    },
    close: async () => {},
  }
}

async function sourceZip(hash: string, wcId?: number): Promise<ZipFile | null> {
  const byOwner = sources.get(hash)
  if (!byOwner) return null
  if (wcId !== undefined) {
    const own = byOwner.get(wcId)
    if (own) {
      const zip = await sourceZipFromEntry(own)
      if (zip) return zip
    }
  }
  for (const source of byOwner.values()) {
    const zip = await sourceZipFromEntry(source)
    if (zip) return zip
  }
  return null
}

/** saved bytes with lazy placeholders swapped back for the original media,
 *  plus the hashes those placeholders named */
export async function materializeLazyDocx(
  bytes: Buffer,
  wcId?: number,
): Promise<{ bytes: Buffer; hashes: Set<string> }> {
  const hashes = await lazyMediaHashesIn(bytes).catch(() => new Set<string>())
  if (hashes.size === 0) return { bytes, hashes }
  const opened = new Map<string, Promise<ZipFile | null>>()
  const full = await materializeDocx(bytes, (hash) => {
    let zip = opened.get(hash)
    if (!zip) opened.set(hash, (zip = sourceZip(hash, wcId)))
    return zip
  })
  return { bytes: full, hashes }
}

/** after a save landed a full copy at `filePath`, serve those hashes from it;
 *  an encrypted save passes the plain bytes instead, since the file cannot be read by range */
export function pointLazyMediaAt(
  hashes: Set<string>,
  filePath: string,
  wcId: number,
  plain?: Buffer,
): void {
  for (const hash of hashes) {
    registerSource(hash, filePath, wcId)
    const source = sources.get(hash)?.get(wcId)
    if (source) {
      source.bytes = plain
      source.table = undefined
      source.memTable = undefined
    }
  }
}

/** the picture behind a lazy URL, or null when it is not served (any more) */
export async function readLazyMedia(url: string): Promise<{ body: Buffer; mime: string } | null> {
  const ref = parseLazyMediaUrl(url)
  if (!ref || !isLazyMediaPart(ref.partPath)) return null
  const byOwner = sources.get(ref.hash)
  if (!byOwner) return null
  let entry: ZipEntry | undefined
  let raw: Buffer | null = null
  for (const source of byOwner.values()) {
    try {
      const zip = await sourceZipFromEntry(source)
      const hit = zip?.entries.get(ref.partPath)
      if (zip && hit && (hit.method === 0 || hit.method === 8)) {
        entry = hit
        raw = await zip.read(hit.dataOffset, hit.csize)
        break
      }
    } catch {
      entry = undefined
      raw = null
    }
    for (const fbPath of source.fallbackPaths ?? []) {
      try {
        const fbEntries = await entriesOfPath(fbPath).catch(() => null)
        const fbEntry = fbEntries?.get(ref.partPath)
        if (fbEntry && (fbEntry.method === 0 || fbEntry.method === 8)) {
          entry = fbEntry
          raw = await readRange(fbPath, fbEntry.dataOffset, fbEntry.csize)
          break
        }
      } catch {
        entry = undefined
        raw = null
      }
    }
    if (entry && raw) break
  }
  if (!entry || !raw) return null
  if (entry.usize > MAX_LAZY_MEDIA_ENTRY_BYTES) return null
  const ext = ref.partPath.split('.').pop()?.toLowerCase() ?? ''
  return {
    body:
      entry.method === 0
        ? raw
        : await inflateRawAsync(raw, { maxOutputLength: MAX_LAZY_MEDIA_ENTRY_BYTES }),
    mime: MIME[ext] ?? 'application/octet-stream',
  }
}

export function registerLazyMediaProtocol(): void {
  if (DOCX_MEDIA_SCHEME_PRIVILEGE.scheme !== LAZY_MEDIA_SCHEME) {
    throw new Error('lazy media scheme privilege registered under another name')
  }
  if (protocol.isProtocolHandled(LAZY_MEDIA_SCHEME)) return
  protocol.handle(LAZY_MEDIA_SCHEME, async (request) => {
    try {
      const cors = resolveMediaCorsHeaders(
        request.headers?.get?.('origin'),
        'docs',
        app ? !app.isPackaged : false,
      )
      if (!cors.ok) return new Response(null, { status: 403 })

      const handed = takeHandoff(request.url)
      if (handed) {
        return new Response(new Uint8Array(handed), {
          headers: {
            'Content-Type': 'application/octet-stream',
            'Content-Length': String(handed.byteLength),
            ...cors.headers,
          },
        })
      }
      const media = await readLazyMedia(request.url)
      if (!media) return new Response(null, { status: 404 })
      return new Response(new Uint8Array(media.body), {
        headers: {
          'Content-Type': media.mime,
          ...cors.headers,
        },
      })
    } catch {
      return new Response(null, { status: 404 })
    }
  })
}
