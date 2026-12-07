import { basename, join, resolve, sep } from 'node:path'

/**
 * Sanitize an export base name so path separators, drive letters, `..` traversal,
 * and control characters can never escape the target export directory.
 */
export function sanitizeExportBaseName(baseName: string): string {
  const raw = typeof baseName === 'string' ? baseName : ''
  const base = basename(raw.replace(/\\/g, '/'))
  if (!base || base === '.' || base === '..') return 'slide'
  const cleaned = [...base.replace(/\.\.+/g, '_')]
    .map((ch) => {
      const code = ch.charCodeAt(0)
      return code < 0x20 || code === 0x7f || '/\\:*?"<>|'.includes(ch) ? '_' : ch
    })
    .join('')
    .replace(/^[\s._]+|[\s._]+$/g, '')
  return cleaned || 'slide'
}

/**
 * File paths for a page-image export, in page order: <baseName>-NN.<ext> …
 * The zero-padding width follows the total page count (3 digits for ≥100 pages)
 * so file browsers sort the pages naturally.
 */
export function buildExportImagePaths(
  dir: string,
  baseName: string,
  count: number,
  ext: 'png' | 'jpg',
): string[] {
  const pad = count >= 100 ? 3 : 2
  const safeBase = sanitizeExportBaseName(baseName)
  const resolvedDir = resolve(dir)
  const dirPrefix = resolvedDir.endsWith(sep) ? resolvedDir : `${resolvedDir}${sep}`
  return Array.from({ length: Math.max(0, count) }, (_, i) => {
    const candidate = join(dir, `${safeBase}-${String(i + 1).padStart(pad, '0')}.${ext}`)
    const resolved = resolve(candidate)
    if (!resolved.startsWith(dirPrefix)) {
      throw new Error(`Refusing export path outside target directory: ${candidate}`)
    }
    return candidate
  })
}
