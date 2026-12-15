#!/usr/bin/env node
// Rewrites the built JavaScript bundles so their text is plain ASCII.
//
// Why: V8 (and Blink, for renderer scripts) keeps every loaded script's source
// in memory for lazy compilation, and stores it two bytes per character as
// soon as one character is outside Latin-1. The big bundles carry UI strings
// in Vietnamese, Chinese, Thai and so on, so a 13 MB main bundle costs ~27 MB
// and a 21 MB Sheets renderer ~42 MB, per process. Written with \uXXXX escapes
// instead, the same code is stored one byte per character, about half.
//
// What changes: only the spelling of characters above U+007F inside string
// literals, untagged template literals, regular expression literals,
// identifiers and comments. Values and names are identical. Tagged templates
// (whose raw text a tag can read) are left as they are. Every rewritten file is parsed
// again and its literal values compared with the original before it is kept.
//
// Usage: node tools/ascii-bundles.mjs [dir ...]   (defaults to apps/*/out)
import { parse } from 'acorn'
import { readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const MIN_BYTES = 64 * 1024

function hex4(code) {
  return '\\u' + code.toString(16).toUpperCase().padStart(4, '0')
}

/**
 * Escape every code point above 0x7F in `text`. `astralBraces` writes astral
 * code points as \u{...} (regex u/v mode); otherwise as a surrogate pair,
 * which is the same two code units the literal character already was.
 * A non-ASCII character that is itself escaped (odd run of backslashes before
 * it, an identity escape) is replaced together with its backslash.
 */
function escapeNonAscii(text, astralBraces) {
  let out = ''
  let backslashes = 0
  for (let i = 0; i < text.length; i++) {
    const unit = text.charCodeAt(i)
    if (unit <= 0x7f) {
      out += text[i]
      backslashes = text[i] === '\\' ? backslashes + 1 : 0
      continue
    }
    const cp = text.codePointAt(i)
    const astral = cp > 0xffff
    let esc
    if (!astral) esc = hex4(cp)
    else if (astralBraces) esc = '\\u{' + cp.toString(16).toUpperCase() + '}'
    else esc = hex4(text.charCodeAt(i)) + hex4(text.charCodeAt(i + 1))
    if (astral) i++
    if (backslashes % 2 === 1) out = out.slice(0, -1)
    out += esc
    backslashes = 0
  }
  return out
}

function parseSource(code) {
  const comments = []
  const opts = { ecmaVersion: 'latest', allowHashBang: true, ranges: false, onComment: comments }
  try {
    return { ast: parse(code, { ...opts, sourceType: 'module' }), comments }
  } catch {
    comments.length = 0
    return {
      ast: parse(code, { ...opts, sourceType: 'script', allowReturnOutsideFunction: true }),
      comments,
    }
  }
}

/** Depth-first walk with the parent node. */
function walk(node, visit, parent = null) {
  if (!node || typeof node.type !== 'string') return
  visit(node, parent)
  for (const key of Object.keys(node)) {
    const value = node[key]
    if (Array.isArray(value)) {
      for (const child of value)
        if (child && typeof child.type === 'string') walk(child, visit, node)
    } else if (value && typeof value.type === 'string') walk(value, visit, node)
  }
}

const hasNonAscii = (s) => /\P{ASCII}/u.test(s)

function collectEdits(code, ast, comments) {
  const edits = []
  walk(ast, (node, parent) => {
    if (node.type === 'Literal' && typeof node.value === 'string') {
      const inner = code.slice(node.start + 1, node.end - 1)
      if (hasNonAscii(inner))
        edits.push([node.start + 1, node.end - 1, escapeNonAscii(inner, false)])
    } else if (node.type === 'Literal' && node.regex) {
      const body = code.slice(node.start + 1, node.start + 1 + node.regex.pattern.length)
      if (body !== node.regex.pattern) throw new Error(`regex slice mismatch at ${node.start}`)
      if (hasNonAscii(body)) {
        const unicode = /[uv]/.test(node.regex.flags)
        edits.push([node.start + 1, node.start + 1 + body.length, escapeNonAscii(body, unicode)])
      }
    } else if (node.type === 'Identifier' || node.type === 'PrivateIdentifier') {
      // identifiers accept \u escapes too (astral only in the \u{...} form)
      const text = code.slice(node.start, node.end)
      if (hasNonAscii(text)) edits.push([node.start, node.end, escapeNonAscii(text, true)])
    } else if (node.type === 'TemplateLiteral' && parent?.type !== 'TaggedTemplateExpression') {
      for (const quasi of node.quasis) {
        const raw = code.slice(quasi.start, quasi.end)
        if (hasNonAscii(raw)) edits.push([quasi.start, quasi.end, escapeNonAscii(raw, false)])
      }
    }
  })
  for (const c of comments) {
    const text = code.slice(c.start, c.end)
    // escapes inside a comment change nothing; they only keep the text readable
    if (hasNonAscii(text)) edits.push([c.start, c.end, escapeNonAscii(text, false)])
  }
  // a shorthand property ({ a }) reports one identifier as both key and value
  const seen = new Set()
  return edits
    .sort((a, b) => a[0] - b[0])
    .filter(([start, end]) => {
      const key = `${start}:${end}`
      if (seen.has(key)) return false
      seen.add(key)
      return true
    })
}

/** Compare literal values, template cooked strings and node shapes. */
function assertSameValues(a, b) {
  const listA = []
  const listB = []
  const collect = (list) => (node) => {
    if (node.type === 'Literal') {
      list.push(
        node.regex ? `re:${node.regex.flags}` : `lit:${typeof node.value}:${String(node.value)}`,
      )
    } else if (node.type === 'TemplateElement') list.push(`tpl:${node.value.cooked}`)
    else if (node.type === 'Identifier' || node.type === 'PrivateIdentifier')
      list.push(`id:${node.name}`)
    else list.push(node.type)
  }
  walk(a, collect(listA))
  walk(b, collect(listB))
  if (listA.length !== listB.length)
    throw new Error(`node count ${listA.length} != ${listB.length}`)
  for (let i = 0; i < listA.length; i++) {
    if (listA[i] !== listB[i])
      throw new Error(`node ${i} differs: ${listA[i].slice(0, 80)} != ${listB[i].slice(0, 80)}`)
  }
}

/** Regex literals: the escaped pattern must match exactly what the original matched. */
function assertSameRegexes(a, b) {
  const ra = []
  const rb = []
  walk(a, (n) => n.type === 'Literal' && n.regex && ra.push(n.regex))
  walk(b, (n) => n.type === 'Literal' && n.regex && rb.push(n.regex))
  for (let i = 0; i < ra.length; i++) {
    if (ra[i].pattern === rb[i].pattern) continue
    // same pattern once our \u escapes are read back as characters
    const unescape = (p) =>
      p.replace(/\\u\{([0-9A-F]+)\}|\\u([0-9A-F]{4})/g, (_, x, y) =>
        String.fromCodePoint(parseInt(x ?? y, 16)),
      )
    if (unescape(rb[i].pattern) !== unescape(ra[i].pattern) || ra[i].flags !== rb[i].flags) {
      throw new Error(`regex ${i} differs: /${ra[i].pattern}/ vs /${rb[i].pattern}/`)
    }
  }
}

export function asciiBundle(code) {
  if (!hasNonAscii(code)) return null
  const { ast, comments } = parseSource(code)
  const edits = collectEdits(code, ast, comments)
  if (edits.length === 0) return null
  let out = ''
  let pos = 0
  for (const [start, end, text] of edits) {
    if (start < pos) throw new Error(`overlapping edit at ${start}`)
    out += code.slice(pos, start) + text
    pos = end
  }
  out += code.slice(pos)
  const again = parseSource(out)
  assertSameValues(ast, again.ast)
  assertSameRegexes(ast, again.ast)
  return out
}

function* jsFiles(dir) {
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const path = join(dir, entry.name)
    if (entry.isDirectory()) {
      if (entry.name !== 'node_modules') yield* jsFiles(path)
    } else if (/\.(?:c?js|mjs)$/.test(entry.name) && statSync(path).size >= MIN_BYTES) yield path
  }
}

function main() {
  const dirs = process.argv.slice(2)
  const targets = dirs.length
    ? dirs.map((d) => resolve(d))
    : readdirSync(join(ROOT, 'apps'))
        .map((app) => join(ROOT, 'apps', app, 'out'))
        .filter((d) => {
          try {
            return statSync(d).isDirectory()
          } catch {
            return false
          }
        })
  let files = 0
  let wide = 0
  for (const dir of targets) {
    for (const file of jsFiles(dir)) {
      const code = readFileSync(file, 'utf8')
      let out
      try {
        out = asciiBundle(code)
      } catch (err) {
        // never ship a rewrite that could not be proven identical: keep the file as built
        console.warn(`ascii-bundles: kept ${relative(ROOT, file)} unchanged (${err.message})`)
        continue
      }
      if (out === null) continue
      writeFileSync(file, out)
      files++
      const left = [...out].filter((ch) => ch.codePointAt(0) > 0xff).length
      if (left) wide++
      console.log(
        `ascii-bundles: ${relative(ROOT, file)}${left ? ` (${left} chars left in tagged templates)` : ''}`,
      )
    }
  }
  console.log(`ascii-bundles: rewrote ${files} file(s)${wide ? `, ${wide} still wide` : ''}`)
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) main()
