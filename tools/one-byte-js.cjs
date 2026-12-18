'use strict'
/**
 * Rewrites a shipped JavaScript bundle so that every character in it is
 * Latin-1 (U+0000..U+00FF), without changing what the code does.
 *
 * Why: V8 keeps a script's source text in memory for as long as the script
 * lives, as one byte per character when every character fits in Latin-1, and
 * as two bytes per character otherwise. A single Vietnamese letter, emoji or
 * typographic dash anywhere in a 20 MB bundle doubles that copy. The editor
 * bundles carry thousands of such characters (UI strings, font tables, glyph
 * checks), so each window paid twice for its own source.
 *
 * How, in two passes:
 * 1. esbuild reprints the file with charset 'ascii', which writes every string,
 *    template and identifier character above U+007F as an escape. It leaves
 *    tagged-template raw text alone, because escaping would change String.raw.
 * 2. acorn then finds what esbuild prints verbatim: comments and regular
 *    expression literals. Comment text is inert, so its characters become
 *    "\uXXXX" text. Inside a regular expression a character and its \u escape
 *    match the same thing, so those become escapes too ("\u{...}" with the u or
 *    v flag, a surrogate pair without it, which is what the literal character
 *    already was in that mode).
 * Anything still above U+00FF (only raw text of a tagged template) is reported,
 * and the file stays valid either way.
 */
const { readFileSync, writeFileSync } = require('node:fs')

const WIDE = /[\u0100-\u{10ffff}]/u

function countWide(text) {
  let n = 0
  for (const ch of text) if (ch.codePointAt(0) > 0xff) n++
  return n
}

function hex4(code) {
  return code.toString(16).toUpperCase().padStart(4, '0')
}

function escapeCodePoint(cp, unicodeMode) {
  if (cp <= 0xffff) return `\\u${hex4(cp)}`
  if (unicodeMode) return `\\u{${cp.toString(16).toUpperCase()}}`
  const v = cp - 0x10000
  return `\\u${hex4(0xd800 + (v >> 10))}\\u${hex4(0xdc00 + (v & 0x3ff))}`
}

function escapeCommentText(text) {
  let out = ''
  for (const ch of text) {
    const cp = ch.codePointAt(0)
    out += cp > 0xff ? escapeCodePoint(cp, true) : ch
  }
  return out
}

/** `body` is the text between the slashes of a regex literal. */
function escapeRegexBody(body, unicodeMode) {
  let out = ''
  let backslashes = 0
  for (const ch of body) {
    const cp = ch.codePointAt(0)
    if (cp > 0xff) {
      // `\é` (an identity escape, only legal without the u flag) means the
      // character itself, so the backslash goes and the escape takes its place.
      if (backslashes % 2 === 1) out = out.slice(0, -1)
      out += escapeCodePoint(cp, unicodeMode)
      backslashes = 0
      continue
    }
    backslashes = ch === '\\' ? backslashes + 1 : 0
    out += ch
  }
  return out
}

function escapeVerbatimParts(code, acorn) {
  const edits = []
  const onComment = (block, text, start, end) => {
    if (!WIDE.test(text)) return
    const open = block ? '/*' : '//'
    const close = block ? '*/' : ''
    edits.push({ start, end, text: open + escapeCommentText(text) + close })
  }
  const options = {
    ecmaVersion: 'latest',
    allowHashBang: true,
    allowReturnOutsideFunction: true,
    allowAwaitOutsideFunction: true,
    allowImportExportEverywhere: true,
    onComment,
  }
  let tokens
  try {
    tokens = acorn.tokenizer(code, { ...options, sourceType: 'module' })
    tokens = [...tokens]
  } catch {
    edits.length = 0
    tokens = [...acorn.tokenizer(code, { ...options, sourceType: 'script' })]
  }
  for (const token of tokens) {
    if (token.type.label !== 'regexp') continue
    const { pattern, flags } = token.value
    if (!WIDE.test(pattern)) continue
    const unicodeMode = flags.includes('u') || flags.includes('v')
    const literal = code.slice(token.start, token.end)
    const bodyEnd = literal.lastIndexOf('/')
    edits.push({
      start: token.start,
      end: token.end,
      text: '/' + escapeRegexBody(literal.slice(1, bodyEnd), unicodeMode) + literal.slice(bodyEnd),
    })
  }
  edits.sort((a, b) => a.start - b.start)
  const parts = []
  let at = 0
  for (const edit of edits) {
    parts.push(code.slice(at, edit.start), edit.text)
    at = edit.end
  }
  parts.push(code.slice(at))
  return parts.join('')
}

/**
 * Returns the one-byte form of `code`, or `code` itself when it already is.
 * `deps` lets tests pass their own esbuild and acorn.
 */
function toOneByte(code, deps = {}) {
  if (!WIDE.test(code)) return { code, wideBefore: 0, wideAfter: 0 }
  const esbuild = deps.esbuild ?? require('esbuild')
  const acorn = deps.acorn ?? require('acorn')
  const wideBefore = countWide(code)
  const printed = esbuild.transformSync(code, {
    loader: 'js',
    charset: 'ascii',
    legalComments: 'inline',
    logLevel: 'silent',
  }).code
  const result = escapeVerbatimParts(printed, acorn)
  return { code: result, wideBefore, wideAfter: countWide(result) }
}

/** Rewrites one file in place; returns the counts, or null when nothing changed. */
function makeFileOneByte(file, deps) {
  const code = readFileSync(file, 'utf8')
  const out = toOneByte(code, deps)
  if (out.code === code) return null
  writeFileSync(file, out.code)
  return {
    file,
    before: Buffer.byteLength(code),
    after: Buffer.byteLength(out.code),
    ...out,
    code: undefined,
  }
}

module.exports = { toOneByte, makeFileOneByte, countWide, escapeRegexBody, escapeCodePoint }
