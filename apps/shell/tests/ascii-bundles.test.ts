import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'
// @ts-expect-error plain .mjs build tool without type declarations
import { asciiBundle } from '../../../tools/ascii-bundles.mjs'

const rewrite = (code: string): string => (asciiBundle(code) as string | null) ?? code
const evaluate = (code: string): unknown => runInNewContext(code)

const cases: Array<[string, string]> = [
  ['string literal', `'Đã lưu ✓ 中文 🎉'`],
  ['escaped quote and backslash', `"a\\\\é\\"ü"`],
  ['template literal', 'const x = 2; `Tệp ${x} — 第${x}頁 🎉`'],
  ['regex in u mode', `/[à-ỹ🎉]+/u.test('việt🎉')`],
  [
    'regex without u',
    `[/^[^\\x00-\\x7F]+$/.test('đ'), /đ|é/.test('é'), 'đ'.replace(/[đ-ỹ]/g, 'd')]`,
  ],
  ['identifier keys', `const m = { 宋体: 1, 游ゴシック: 2 }; JSON.stringify(m) + m.宋体`],
  ['shorthand and variable', `const giá = 3; JSON.stringify({ giá }) + giá`],
  ['comment', `/* chú thích 注释 */ 1 + 1`],
  ['identity escape', `'\\é' + "\\中"`],
]

describe('ascii-bundles', () => {
  for (const [name, code] of cases) {
    it(`keeps the value of: ${name}`, () => {
      const out = rewrite(code)
      expect([...out].every((ch) => ch.codePointAt(0)! < 0x80)).toBe(true)
      expect(evaluate(out)).toEqual(evaluate(code))
    })
  }

  it('keeps what a regex matches (only its .source text spells the escape)', () => {
    expect(rewrite('/đ|é/g.source')).toBe('/\\u0111|\\u00E9/g.source')
  })

  it('leaves tagged templates as written, since a tag can read the raw text', () => {
    const code = 'String.raw`Đã lưu`'
    expect(rewrite(code)).toBe(code)
    expect(evaluate(rewrite(code))).toBe('Đã lưu')
  })

  it('returns null for code that is already ASCII', () => {
    expect(asciiBundle('const a = "plain"')).toBeNull()
  })
})
