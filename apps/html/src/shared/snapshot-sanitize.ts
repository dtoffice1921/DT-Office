/**
 * Markup-level HTML sanitizer for frozen preview snapshots (runs in both main
 * and renderer as defense in depth alongside DOM sanitization and CSP
 * `script-src 'none'`).
 */

const URL_ATTR_RE =
  /(\s(?:href|xlink:href|src|action|formaction|poster|data|background)\s*=\s*)(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+))/gi

const EVENT_ATTR_RE = /\son[a-z0-9_-]+\s*(?:=\s*(?:"[^"]*"|'[^']*'|[^\s"'=<>`]+))?/gi

const CSS_IMPORT_RE =
  /@import\s+(?:url\s*\(\s*(?:"[^"]*"|'[^']*'|[^)"']*)\s*\)|"[^"]*"|'[^']*')[^;]*;?/gi

/** Strip CSS `@import` rules from `<style>` text so static snapshots never load external sheets. */
export function stripCssImports(css: string): string {
  return css.replace(CSS_IMPORT_RE, '')
}

function normalizeControlFree(raw: string): string {
  return raw
    // eslint-disable-next-line no-control-regex -- strip control/whitespace obfuscation before checking scheme
    .replace(/[\u0000-\u0020]+/g, '')
    .toLowerCase()
}

function isDangerousScheme(rawUrl: string): boolean {
  const normalized = normalizeControlFree(rawUrl)
  return (
    normalized.startsWith('javascript:') ||
    normalized.startsWith('vbscript:') ||
    normalized.startsWith('data:text/html')
  )
}

function isSafeBaseHref(rawHref: string): boolean {
  return normalizeControlFree(rawHref).startsWith('html-asset://')
}

/**
 * Strip `<script>`, `<iframe>`, `<object>`, `<embed>`, `<foreignObject>`,
 * untrusted `<base>`, `<meta http-equiv="refresh">`, CSS `@import`, inline `on*`
 * handlers, form submission `action`/`formaction`, external `<use>` links, and
 * `javascript:`/`vbscript:`/`data:text/html` URLs while keeping rendered DOM,
 * inline `<svg>`, `<style>`, and `<img src="data:image/...">`.
 */
export function stripUnsafeSnapshotMarkup(html: string): string {
  let out = html
    .replace(/<script\b[^>]*>[\s\S]*?<\/script\s*>/gi, '')
    .replace(/<script\b[^>]*\/?>/gi, '')
    .replace(/<(iframe|object|foreignobject)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<(iframe|object|embed|foreignobject)\b[^>]*\/?>/gi, '')
    .replace(/<meta\b[^>]*http-equiv\s*=\s*(?:"refresh"|'refresh'|refresh)\b[^>]*>/gi, '')
    .replace(/<base\b([^<>]*)>/gi, (full, attrs: string) => {
      const m = /\shref\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+))/i.exec(attrs)
      const hrefVal = m ? (m[1] ?? m[2] ?? m[3] ?? '') : ''
      return isSafeBaseHref(hrefVal) ? full : ''
    })
    .replace(/<style(\b[^>]*)>([\s\S]*?)<\/style\s*>/gi, (_full, attrs: string, css: string) => {
      return `<style${attrs}>${stripCssImports(css)}</style>`
    })

  // Sanitize attributes strictly inside opening tags only.
  out = out.replace(/<([a-z][a-z0-9:-]*)(\s[^<>]*?)(\s*\/?)>/gi, (_full, tag: string, attrs: string, close: string) => {
    const lowerTag = tag.toLowerCase()
    let cleaned = attrs.replace(EVENT_ATTR_RE, '')
    cleaned = cleaned.replace(
      URL_ATTR_RE,
      (attrMatch: string, prefix: string, dq?: string, sq?: string, bare?: string) => {
        const val = dq ?? sq ?? bare ?? ''
        const attrNameMatch = /^\s*([a-z:-]+)/i.exec(prefix)
        const lowerAttr = attrNameMatch?.[1]?.toLowerCase() ?? ''
        if (lowerAttr === 'action' || lowerAttr === 'formaction') {
          return ''
        }
        if (lowerTag === 'use' && (lowerAttr === 'href' || lowerAttr === 'xlink:href')) {
          return val.trim().startsWith('#') ? attrMatch : ''
        }
        if (isDangerousScheme(val)) {
          return lowerAttr === 'href' ? `${prefix}"#"` : ''
        }
        return attrMatch
      },
    )
    return `<${tag}${cleaned}${close}>`
  })
  return out
}
