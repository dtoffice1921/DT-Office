import { describe, expect, it } from 'vitest'
import { PHASE_CHUNK_BLOCKS, phaseChunkSize } from '../src/renderer/phased-content'

describe('phaseChunkSize', () => {
  it('keeps the Electron sizing (about 12 chunks, 128 to 2048 blocks)', () => {
    expect(phaseChunkSize(500, false)).toBe(PHASE_CHUNK_BLOCKS)
    expect(phaseChunkSize(6000, false)).toBe(500)
    expect(phaseChunkSize(60000, false)).toBe(2048)
  })

  it('streams the Lite tail in about 4 bigger chunks', () => {
    expect(phaseChunkSize(553, true)).toBe(4 * PHASE_CHUNK_BLOCKS)
    expect(phaseChunkSize(6000, true)).toBe(1500)
    expect(phaseChunkSize(60000, true)).toBe(2048)
  })

  it('uses the Electron sizing outside the Lite shell', () => {
    expect(phaseChunkSize(6000)).toBe(500)
  })
})
