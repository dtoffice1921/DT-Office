import { describe, expect, it } from 'vitest'
import { buildBlankDocx, parseDocx, readPageColor, saveDocx } from '../src'

describe('released documentXml fallback', () => {
  it('reads precomputed pageColor and saves cleanly when parsed.internal.documentXml is cleared', async () => {
    const blank = await buildBlankDocx()
    const parsed = await parseDocx(blank)
    // Simulate renderer releasing the huge documentXml string after parse.
    parsed.internal.documentXml = ''

    expect(readPageColor(parsed)).toBeNull()

    // Unchanged save fast path
    const unchanged = await saveDocx(
      parsed,
      parsed.blocks
        .filter((b) => !b.hidden && b.docxIndex !== null)
        .map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
    )
    expect(unchanged).toBe(parsed.internal.originalBytes)

    // Modified save lazily re-extracts word/document.xml from originalBytes
    const saved = await saveDocx(
      parsed,
      [{ kind: 'xml', xml: '<w:p><w:r><w:t>Updated after releasing documentXml</w:t></w:r></w:p>' }],
      { pageColor: 'F0F4F8' },
    )
    const reparsed = await parseDocx(saved)
    expect(
      reparsed.blocks.some((b) =>
        (b.runs?.map((r) => r.text).join('') ?? '').includes('Updated after releasing documentXml'),
      ),
    ).toBe(true)
    reparsed.internal.documentXml = ''
    expect(readPageColor(reparsed)).toBe('F0F4F8')
  })
})
