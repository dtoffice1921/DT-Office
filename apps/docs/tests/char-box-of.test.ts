import { describe, expect, it } from 'vitest'
import { charBoxOf } from '../src/renderer/pagination-lines'

const box = (top: number, left: number, width: number, height = 19) =>
  ({ top, left, width, height, bottom: top + height, right: left + width }) as DOMRect

describe('charBoxOf', () => {
  it('skips the zero-width box WebKit leaves at the end of the previous line', () => {
    // first character of a wrapped line: an empty box on the line above, then its own
    const r = charBoxOf([box(2289, 710, 0), box(2308, 160, 10)])
    expect(r?.top).toBe(2308)
  })

  it('keeps a lone character box', () => {
    expect(charBoxOf([box(100, 20, 8)])?.top).toBe(100)
  })

  it('falls back to an empty box when the character has no other box', () => {
    expect(charBoxOf([box(50, 30, 0)])?.top).toBe(50)
  })

  it('ignores boxes without height', () => {
    expect(charBoxOf([box(10, 0, 5, 0)])).toBeNull()
    expect(charBoxOf([])).toBeNull()
  })
})
