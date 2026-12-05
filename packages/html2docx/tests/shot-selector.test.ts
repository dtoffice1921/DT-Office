import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { shotSelector } from '../src/convert'

describe('html2docx shotId selector escaping', () => {
  it('escapes quotes, brackets, commas, backslashes, and control characters', () => {
    const payloads = [
      'normal-1',
      'evil"] , body, [data-h2d-id="x',
      'a"b\\c]d',
      'shot\nwith\rcontrol\x00chars',
    ]
    for (const payload of payloads) {
      const sel = shotSelector(payload)
      expect(sel.startsWith('[data-h2d-id="')).toBe(true)
      expect(sel.endsWith('"]')).toBe(true)
      // Must never close the attribute selector early
      const inner = sel.slice('[data-h2d-id="'.length, -'"]'.length)
      expect(inner).not.toMatch(/(?<!\\)"/)
    }
  })

  it('uses shotSelector in convert.ts and escapes shotId in browser/pages.js without raw interpolation', () => {
    const convertSrc = readFileSync(join(__dirname, '../src/convert.ts'), 'utf8')
    expect(convertSrc).not.toContain('`[data-h2d-id="${shotId}"]`')
    expect(convertSrc).toContain('shotSelector(id)')

    const pagesSrc = readFileSync(join(__dirname, '../src/browser/pages.js'), 'utf8')
    expect(pagesSrc).not.toContain('node.shotId}')
  })
})
