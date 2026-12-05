/**
 * Markup-level HTML sanitizer for frozen preview snapshots (runs in both main
 * and renderer as defense in depth alongside DOM sanitization and CSP
 * `script-src 'none'`).
 */

const URL_ATTR_RE =
  /(\s(?:href|xlink:href|src|action|formaction|poster|data|background)\s*=\s*)(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+))/gi

const EVENT_ATTR_RE = /\son[a-z0-9_-]+\s*(?:=\s*(?:"[^"]*"|'[^']*'|[^\s"'=<>`]+))?/gi

function isDangerousScheme(rawUrl: string): boolean {
  const normalized = rawUrl
    // eslint-disable-next-line no-control-regex -- strip control/whitespace obfuscation before checking scheme
    .replace(/[\u0000-\u0020]+/g, '')
    .toLowerCase()
  return (
    normalized.startsWith('javascript:') ||
    normalized.startsWith('vbscript:') ||
    normalized.startsWith('data:text/html')
  )
}

/**
 * Strip `<script>` elements, `<meta http-equiv="refresh">`, inline `on*`
 * handlers, and `javascript:`/`vbscript:` URLs while keeping rendered DOM,
 * inline `<svg>`, `<style>`, and `<img src="data:image/...">`.
 */
export function stripUnsafeSnapshotMarkup(html: string): string {
  let out = html
    .replace(/<script\b[^>]*>[\s\S]*?<\/script\s*>/gi, '')
    .replace(/<script\b[^>]*\/?>/gi, '')
    .replace(/<meta\b[^>]*http-equiv\s*=\s*(?:"refresh"|'refresh'|refresh)\b[^>]*>/gi, '')

  // Sanitize attributes strictly inside opening tags only.
  out = out.replace(/<([a-z][a-z0-9:-]*)(\s[^<>]*?)(\s*\/?)>/gi, (full, tag: string, attrs: string, close: string) => {
    let cleaned = attrs.replace(EVENT_ATTR_RE, '')
    cleaned = cleaned.replace(
      URL_ATTR_RE,
      (attrMatch: string, prefix: string, dq?: string, sq?: string, bare?: string) => {
        const val = dq ?? sq ?? bare ?? ''
        if (isDangerousScheme(val)) {
          return /^\s*href\b/i.test(prefix) ? `${prefix}"#"` : ''
        }
        return attrMatch
      },
    )
    return `<${tag}${cleaned}${close}>`
  })
  return out
}
