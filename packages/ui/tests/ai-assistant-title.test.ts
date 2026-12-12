import { LANGS } from '@genoffice/i18n'
import { afterEach, expect, it, vi } from 'vitest'
import { aiAssistantTitle } from '../src/ai-assistant-title'

afterEach(() => vi.unstubAllGlobals())

it('preserves Electron titles', () => {
  expect(aiAssistantTitle('vi')).toBe('Gemini AI')
  expect(aiAssistantTitle('en', 'Original')).toBe('Original')
})

it('uses localized, provider-neutral titles for Lite', () => {
  vi.stubGlobal('__TAURI_INTERNALS__', {})
  expect(aiAssistantTitle('vi')).toBe('Trợ lý AI')
  expect(aiAssistantTitle('en')).toBe('AI assistant')
  for (const lang of LANGS) {
    expect(aiAssistantTitle(lang)).toBeTruthy()
    expect(aiAssistantTitle(lang)).not.toContain('Gemini')
  }
})
