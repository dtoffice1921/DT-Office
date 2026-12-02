import { describe, expect, it } from 'vitest'
import { resolveNamingProvider } from '../src/main/ai-naming-provider'

/**
 * The naming service used to resolve its provider on its own: a hardcoded list
 * of three ids, and the key read out of the settings file. That list did not
 * know every provider the build can talk to, and it never saw the Genspark
 * key — which lives in the login state, not in the file — so for the default
 * account the call failed and the feature quietly did nothing.
 *
 * These assertions are the evidence that the provider is now resolved the way
 * the rest of the app resolves it.
 */

describe('resolveNamingProvider', () => {
  it('takes the Gemini API key from the environment when not stored in settings', () => {
    const prev = process.env.GEMINI_API_KEY
    process.env.GEMINI_API_KEY = 'gemini-env-key'
    try {
      const resolved = resolveNamingProvider({}, '')
      expect(resolved?.provider).toBe('gemini')
      expect(resolved?.config.apiKey).toBe('gemini-env-key')
    } finally {
      if (prev === undefined) delete process.env.GEMINI_API_KEY
      else process.env.GEMINI_API_KEY = prev
    }
  })

  it('declines when Gemini is selected and no API key is configured', () => {
    const prev = process.env.GEMINI_API_KEY
    delete process.env.GEMINI_API_KEY
    try {
      expect(resolveNamingProvider({}, '')).toBeNull()
    } finally {
      if (prev !== undefined) process.env.GEMINI_API_KEY = prev
    }
  })

  it('declines when the settings file could not be read at all and no env key is set', () => {
    const prev = process.env.GEMINI_API_KEY
    delete process.env.GEMINI_API_KEY
    try {
      expect(resolveNamingProvider(null, '')).toBeNull()
    } finally {
      if (prev !== undefined) process.env.GEMINI_API_KEY = prev
    }
  })

  it('honors a configured provider', () => {
    const resolved = resolveNamingProvider(
      {
        provider: 'anthropic',
        providers: { anthropic: { apiKey: 'sk-ant', model: 'claude-sonnet-4-6' } },
      },
      '',
    )
    expect(resolved?.provider).toBe('anthropic')
    expect(resolved?.config.apiKey).toBe('sk-ant')
    expect(resolved?.config.model).toBe('claude-sonnet-4-6')
  })

  it('falls back to Gemini when the configured provider is half-filled', () => {
    const prev = process.env.GEMINI_API_KEY
    process.env.GEMINI_API_KEY = 'gemini-env-key'
    try {
      const resolved = resolveNamingProvider(
        {
          provider: 'anthropic',
          providers: { anthropic: { apiKey: 'sk-ant', model: '' } },
        },
        '',
      )
      expect(resolved?.provider).toBe('gemini')
      expect(resolved?.config.apiKey).toBe('gemini-env-key')
    } finally {
      if (prev === undefined) delete process.env.GEMINI_API_KEY
      else process.env.GEMINI_API_KEY = prev
    }
  })

  it('falls back to Gemini for a provider this build does not have', () => {
    const prev = process.env.GEMINI_API_KEY
    process.env.GEMINI_API_KEY = 'gemini-env-key'
    try {
      const resolved = resolveNamingProvider(
        { provider: 'not-a-provider', providers: {} },
        '',
      )
      expect(resolved?.provider).toBe('gemini')
    } finally {
      if (prev === undefined) delete process.env.GEMINI_API_KEY
      else process.env.GEMINI_API_KEY = prev
    }
  })

  it('does not need a key for codex', () => {
    const resolved = resolveNamingProvider({ provider: 'codex', providers: {} }, '')
    expect(resolved?.provider).toBe('codex')
  })

  it("resolves a custom endpoint's key from the environment", () => {
    process.env.GENOFFICE_NAMING_TEST_KEY = 'from-env'
    try {
      const resolved = resolveNamingProvider(
        {
          provider: 'custom',
          providers: {
            custom: {
              apiKey: '',
              model: 'local-model',
              baseUrl: 'http://127.0.0.1:11434/v1',
              profile: { apiKeyEnv: 'GENOFFICE_NAMING_TEST_KEY' },
            },
          },
        },
        '',
      )
      expect(resolved?.provider).toBe('custom')
      expect(resolved?.config.apiKey).toBe('from-env')
    } finally {
      delete process.env.GENOFFICE_NAMING_TEST_KEY
    }
  })
})
