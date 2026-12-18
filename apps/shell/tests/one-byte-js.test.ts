import { createRequire } from 'node:module'
import { resolve } from 'node:path'
import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'

const require = createRequire(import.meta.url)
const { toOneByte, countWide, escapeRegexBody } = require(
  resolve(import.meta.dirname, '../../../tools/one-byte-js.cjs'),
) as {
  toOneByte: (code: string) => { code: string; wideBefore: number; wideAfter: number }
  countWide: (text: string) => number
  escapeRegexBody: (body: string, unicodeMode: boolean) => string
}

/** Runs `code` as a script and returns what it leaves in `out`. */
function run(code: string): unknown {
  const sandbox: { out?: unknown } = { out: undefined }
  runInNewContext(code, sandbox)
  return sandbox.out
}

describe('one-byte bundles', () => {
  it('leaves a file that is already one-byte untouched', () => {
    const code = 'const a = "caf\u00e9"; // plain Latin-1\n'
    expect(toOneByte(code).code).toBe(code)
  })

  it('removes every character above U+00FF and keeps what the code does', () => {
    const code = [
      '// Vietnamese comment: chữ tiếng Việt — with a dash',
      '/* block comment with an emoji 😀 */',
      'const s = "Mở tệp Word"',
      'const t = `Đã lưu ${1 + 1} tệp ’`',
      'const raw = String.raw`thô ’`',
      'const re1 = /[à-ỹ]+/u',
      'const re2 = /^[•◦▪➢❖✓]$/',
      'const re3 = /[😀]/u',
      'const re4 = /😀/',
      'const re5 = /\\ỹ/',
      'const ê = "biến"',
      'out = [s, t, raw, re1.test("ệ"), re1.test("a"), re2.test("✓"), re2.test("x"),',
      '  re3.test("😀"), re4.test("😀"), re5.test("ỹ"), ê]',
    ].join('\n')
    const result = toOneByte(code)
    expect(result.wideBefore).toBeGreaterThan(0)
    // Only String.raw's text keeps its wide character: escaping it would change the value.
    expect(result.wideAfter).toBe(1)
    expect(countWide(result.code.replace('String.raw`thô ’`', ''))).toBe(0)
    expect(run(result.code)).toEqual(run(code))
  })

  it('escapes astral characters in a regex the way its flags read them', () => {
    expect(escapeRegexBody('😀', true)).toBe('\\u{1F600}')
    expect(escapeRegexBody('😀', false)).toBe('\\uD83D\\uDE00')
    // an identity escape loses its backslash; an escaped backslash keeps both
    expect(escapeRegexBody('\\ỹ', false)).toBe('\\u1EF9')
    expect(escapeRegexBody('\\\\ỹ', false)).toBe('\\\\\\u1EF9')
  })

  it('handles CommonJS with a hashbang and top-level return', () => {
    const code = '#!/usr/bin/env node\n"use strict"\nif (true) { out = "đúng" }\n'
    const result = toOneByte(code)
    expect(result.wideAfter).toBe(0)
    expect(result.code.startsWith('#!/usr/bin/env node\n')).toBe(true)
    expect(run(result.code.replace(/^#!.*\n/, ''))).toBe('đúng')
  })
})
