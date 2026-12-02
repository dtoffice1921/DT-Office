import { describe, expect, it } from 'vitest'
import {
  DEFAULT_GEMINI_MODEL,
  formatGeminiError,
  generateContent,
  generateStreamingContent,
  getGeminiApiKey,
  getGeminiClient,
} from '../src/geminiService'

describe('geminiService', () => {
  it('defaults to gemini-3.5-flash-lite model', () => {
    expect(DEFAULT_GEMINI_MODEL).toBe('gemini-3.5-flash-lite')
  })

  it('reads API key from parameter or environment', () => {
    expect(getGeminiApiKey('custom-key')).toBe('custom-key')
  })

  it('throws descriptive error when API key is missing', () => {
    expect(() => getGeminiClient('')).toThrow(
      'Vui lòng cấu hình GEMINI_API_KEY trong tệp .env',
    )
  })

  it('formats 429 rate limit errors with friendly Vietnamese message', () => {
    const err = new Error('HTTP 429 Too Many Requests: quota exceeded')
    const formatted = formatGeminiError(err)
    expect(formatted.message).toContain('Rate Limit 429')
  })

  it('formats 401/403 unauthorized errors with friendly Vietnamese message', () => {
    const err = new Error('HTTP 401: API key not valid')
    const formatted = formatGeminiError(err)
    expect(formatted.message).toContain('Unauthorized 401/403')
  })

  it('generateStreamingContent throws when apiKey is missing', async () => {
    await expect(
      generateStreamingContent({
        prompt: 'test prompt',
        apiKey: '',
        onChunk: () => {},
      }),
    ).rejects.toThrow('Vui lòng cấu hình GEMINI_API_KEY trong tệp .env')
  })

  it('generateContent throws when apiKey is missing', async () => {
    await expect(
      generateContent({
        prompt: 'test prompt',
        apiKey: '',
      }),
    ).rejects.toThrow('Vui lòng cấu hình GEMINI_API_KEY trong tệp .env')
  })
})
