/**
 * An explicit `w:before="0"` cancels the style's space-before in Word. It must
 * be written for a generated paragraph (one split off with Enter), exactly as
 * `w:after="0"` already is.
 */
import { describe, expect, it } from 'vitest'
import { generateParagraphXml, mergePPrFormat, type GenerateContext } from '../src/index'

const CTX = { headingStyleIds: new Map() } as unknown as GenerateContext

describe('w:spacing w:before="0"', () => {
  it('is written for a generated paragraph', () => {
    const xml = generateParagraphXml(
      { type: 'paragraph', runs: [{ text: 'x' }], format: { spaceBefore: 0, spaceAfter: 0 } },
      CTX,
    )
    expect(xml).toContain('w:before="0"')
    expect(xml).toContain('w:after="0"')
  })

  it('stays absent when the paragraph sets no space-before', () => {
    const xml = generateParagraphXml(
      { type: 'paragraph', runs: [{ text: 'x' }], format: { spaceAfter: 100 } },
      CTX,
    )
    expect(xml).not.toContain('w:before=')
  })

  it('is written when an edit sets it on a paragraph that had none', () => {
    const raw = '<w:pPr><w:spacing w:after="100"/></w:pPr>'
    expect(mergePPrFormat(raw, { spaceBefore: 0, spaceAfter: 100 })).toContain('w:before="0"')
  })
})
