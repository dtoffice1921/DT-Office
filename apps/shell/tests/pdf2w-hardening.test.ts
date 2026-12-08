import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { cleanLatex, latexToOmmlXml } from '../src/renderer/src/Pdf2wModule'

describe('pdf2w hardening & formula preservation', () => {
  it('preserves \\left/\\right and \\text/\\mathrm for OMML generation', () => {
    const cleaned = cleanLatex(String.raw`\left( \frac{1}{2} \right) \cdot \mathrm{kg} + \text{m}`)
    expect(cleaned).toContain(String.raw`\left(`)
    expect(cleaned).toContain(String.raw`\right)`)
    expect(cleaned).toContain(String.raw`\mathrm{kg}`)
    expect(cleaned).toContain(String.raw`\text{m}`)

    const omml = latexToOmmlXml(String.raw`\left( \frac{a}{b} \right) + \mathrm{H}_2\mathrm{O}`)
    expect(omml).not.toBeNull()
    expect(omml).toContain('<m:oMath>')
  })

  it('uses Cambria Math, real Gemini status, drop authorization, header API key, and Latin Ampe', () => {
    const moduleSrc = readFileSync(
      join(import.meta.dirname, '../src/renderer/src/Pdf2wModule.tsx'),
      'utf8',
    )
    expect(moduleSrc).toContain('Lực Ampe')
    expect(moduleSrc).not.toContain('Lực Амpe')
    expect(moduleSrc).toContain('<m:mathFont m:val="Cambria Math"/>')
    expect(moduleSrc).not.toContain('setGeminiConfigured(hasKey || true)')
    expect(moduleSrc).toContain('pdf2wAuthorizeDroppedPdf')

    const serviceSrc = readFileSync(
      join(import.meta.dirname, '../src/main/pdf2w-service.ts'),
      'utf8',
    )
    expect(serviceSrc).toContain("'x-goog-api-key': apiKey")
    expect(serviceSrc).not.toContain(':generateContent?key=')
    expect(serviceSrc).toContain('GEMINI_VISION_TIMEOUT_MS')
    expect(serviceSrc).toContain("thinkingLevel: 'low'")
    expect(serviceSrc).toContain('32_768')
    expect(serviceSrc).toContain('gemini-4-hydrogen')
  })
})
