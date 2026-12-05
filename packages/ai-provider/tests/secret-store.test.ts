import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import {
  ENCRYPTED_SECRET_PREFIX,
  decryptAiSettingsSecrets,
  decryptSecret,
  encryptAiSettingsSecrets,
  encryptSecret,
  isEncryptedSecret,
  migrateLegacyPlaintextSecrets,
  setSafeStorageForTests,
  type SafeStorageLike,
} from '../src/secret-store'

function makeMockSafeStorage(available = true): SafeStorageLike {
  const tag = 'MOCK_SEALED:'
  return {
    isEncryptionAvailable: () => available,
    encryptString: (plain) => Buffer.from(`${tag}${plain}`, 'utf8'),
    decryptString: (buf) => {
      const s = buf.toString('utf8')
      if (!s.startsWith(tag)) throw new Error('bad ciphertext')
      return s.slice(tag.length)
    },
  }
}

describe('secret-store', () => {
  afterEach(() => {
    setSafeStorageForTests(undefined)
  })

  it('encrypts and decrypts secrets with enc:v1 prefix when safeStorage is available', () => {
    const storage = makeMockSafeStorage(true)
    const enc = encryptSecret('AIzaSySecret123', storage)
    expect(isEncryptedSecret(enc)).toBe(true)
    expect(enc).not.toContain('AIzaSySecret123')
    expect(encryptSecret(enc, storage)).toBe(enc)
    expect(decryptSecret(enc, storage)).toBe('AIzaSySecret123')
    // Tampered ciphertext fails closed to empty string
    expect(decryptSecret(`${ENCRYPTED_SECRET_PREFIX}AAAA`, storage)).toBe('')
  })

  it('falls back cleanly when safeStorage is unavailable', () => {
    const unavailable = makeMockSafeStorage(false)
    expect(encryptSecret('plain-key', unavailable)).toBe('plain-key')
    expect(decryptSecret('plain-key', unavailable)).toBe('plain-key')
    expect(decryptSecret(`${ENCRYPTED_SECRET_PREFIX}AAAA`, unavailable)).toBe('')
    expect(encryptSecret('plain-key', null)).toBe('plain-key')
  })

  it('encrypts and decrypts nested AiSettings slots', () => {
    const storage = makeMockSafeStorage(true)
    const input = {
      provider: 'gemini',
      providers: {
        gemini: { apiKey: 'gem-key', model: 'gemini-3.5-flash-lite' },
        openai: { apiKey: '', model: 'gpt-5' },
      },
      customEndpoints: [{ id: 'c1', name: 'C1', baseUrl: 'https://x.test', apiKey: 'cust-key', model: 'm' }],
      media: {
        imageProvider: 'gemini',
        analysisProvider: 'gemini',
        videoAnalysisProvider: 'gemini',
        providers: { gemini: { apiKey: 'med-key', imageModel: '', analysisModel: '' } },
      },
      search: {
        provider: 'serper',
        providers: { serper: { apiKey: 'serp-key' } },
      },
    }

    const encrypted = encryptAiSettingsSecrets(input, storage)
    expect(isEncryptedSecret(encrypted.providers.gemini.apiKey)).toBe(true)
    expect(encrypted.providers.openai.apiKey).toBe('')
    expect(isEncryptedSecret(encrypted.customEndpoints[0]!.apiKey)).toBe(true)
    expect(isEncryptedSecret(encrypted.media.providers.gemini.apiKey)).toBe(true)
    expect(isEncryptedSecret(encrypted.search.providers.serper.apiKey)).toBe(true)

    const decrypted = decryptAiSettingsSecrets(encrypted, storage)
    expect(decrypted).toEqual(input)
  })

  it('migrates plaintext keys from ai-settings, app-settings, legacy config, and .env and removes plaintext', () => {
    const base = mkdtempSync(join(tmpdir(), 'secret-migrate-'))
    const appDir = join(base, 'DT Office')
    mkdirSync(appDir, { recursive: true })
    const aiSettingsPath = join(appDir, 'ai-settings.json')
    const appSettingsPath = join(appDir, 'app-settings.json')
    const legacyConfigPath = join(base, '.pdf2word_config.json')
    const envPath = join(appDir, '.env')
    const storage = makeMockSafeStorage(true)

    writeFileSync(
      aiSettingsPath,
      JSON.stringify({ provider: 'openai', providers: { openai: { apiKey: 'sk-openai-123', model: 'gpt-5' } } }),
    )
    writeFileSync(
      appSettingsPath,
      JSON.stringify({ fileSearch: { rerank: true, endpoint: 'openrouter', keys: { openrouter: 'or-key-123' } } }),
    )
    writeFileSync(legacyConfigPath, JSON.stringify({ api_key: 'legacy-gem-key' }))
    writeFileSync(envPath, 'GEMINI_API_KEY=env-gem-key\nGEMINI_MODEL=gemini-3.5-flash\n')

    try {
      const summary = migrateLegacyPlaintextSecrets({
        aiSettingsPaths: [aiSettingsPath],
        appSettingsPaths: [appSettingsPath],
        primaryAiSettingsPath: aiSettingsPath,
        legacyConfigPath,
        envPaths: [envPath],
        storage,
      })

      expect(summary.encryptedAvailable).toBe(true)
      expect(summary.migratedAiSettings).toBe(1)
      expect(summary.migratedAppSettings).toBe(1)
      expect(summary.migratedLegacyConfig).toBe(true)
      expect(summary.migratedEnvFiles).toBe(1)

      const aiDisk = JSON.parse(readFileSync(aiSettingsPath, 'utf8'))
      expect(isEncryptedSecret(aiDisk.providers.openai.apiKey)).toBe(true)
      expect(decryptSecret(aiDisk.providers.openai.apiKey, storage)).toBe('sk-openai-123')
      // legacy ~/.pdf2word_config.json landed first in providers.gemini.apiKey and was deleted
      expect(isEncryptedSecret(aiDisk.providers.gemini.apiKey)).toBe(true)
      expect(decryptSecret(aiDisk.providers.gemini.apiKey, storage)).toBe('legacy-gem-key')
      expect(aiDisk.providers.gemini.model).toBe('gemini-3.5-flash')
      expect(existsSync(legacyConfigPath)).toBe(false)

      // .env had GEMINI_API_KEY stripped while keeping non-secret GEMINI_MODEL
      const envAfter = readFileSync(envPath, 'utf8')
      expect(envAfter).not.toContain('GEMINI_API_KEY')
      expect(envAfter).toContain('GEMINI_MODEL=gemini-3.5-flash')

      // app-settings fileSearch.keys encrypted on disk
      const appDisk = JSON.parse(readFileSync(appSettingsPath, 'utf8'))
      expect(isEncryptedSecret(appDisk.fileSearch.keys.openrouter)).toBe(true)
      expect(decryptSecret(appDisk.fileSearch.keys.openrouter, storage)).toBe('or-key-123')
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })

  it('preserves legacy files intact when safeStorage is unavailable', () => {
    const base = mkdtempSync(join(tmpdir(), 'secret-migrate-fallback-'))
    const aiSettingsPath = join(base, 'ai-settings.json')
    const legacyConfigPath = join(base, '.pdf2word_config.json')
    const envPath = join(base, '.env')
    writeFileSync(legacyConfigPath, JSON.stringify({ api_key: 'keep-me' }))
    writeFileSync(envPath, 'GEMINI_API_KEY=keep-env\n')

    try {
      const summary = migrateLegacyPlaintextSecrets({
        aiSettingsPaths: [aiSettingsPath],
        primaryAiSettingsPath: aiSettingsPath,
        legacyConfigPath,
        envPaths: [envPath],
        storage: makeMockSafeStorage(false),
      })
      expect(summary.encryptedAvailable).toBe(false)
      expect(existsSync(legacyConfigPath)).toBe(true)
      expect(readFileSync(envPath, 'utf8')).toContain('GEMINI_API_KEY=keep-env')
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })

  it('does not delete legacy plaintext keys when read-back decryption verification fails', () => {
    const base = mkdtempSync(join(tmpdir(), 'secret-migrate-verify-fail-'))
    const aiSettingsPath = join(base, 'ai-settings.json')
    const legacyConfigPath = join(base, '.pdf2word_config.json')
    const envPath = join(base, '.env')
    writeFileSync(aiSettingsPath, JSON.stringify({ provider: 'gemini', providers: { gemini: { apiKey: 'keep-ai' } } }))
    writeFileSync(legacyConfigPath, JSON.stringify({ api_key: 'keep-legacy' }))
    writeFileSync(envPath, 'GEMINI_API_KEY=keep-env\n')

    const brokenDecryptStorage: SafeStorageLike = {
      isEncryptionAvailable: () => true,
      encryptString: (plain) => Buffer.from(plain, 'utf8'),
      decryptString: () => {
        throw new Error('keychain verification failed')
      },
    }

    try {
      const summary = migrateLegacyPlaintextSecrets({
        aiSettingsPaths: [aiSettingsPath],
        primaryAiSettingsPath: aiSettingsPath,
        legacyConfigPath,
        envPaths: [envPath],
        storage: brokenDecryptStorage,
      })
      expect(summary.migratedAiSettings).toBe(0)
      expect(summary.migratedLegacyConfig).toBe(false)
      expect(summary.migratedEnvFiles).toBe(0)
      expect(JSON.parse(readFileSync(aiSettingsPath, 'utf8')).providers.gemini.apiKey).toBe(
        'keep-ai',
      )
      expect(existsSync(legacyConfigPath)).toBe(true)
      expect(readFileSync(envPath, 'utf8')).toContain('GEMINI_API_KEY=keep-env')
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })

  it('does not crash when decrypting stale/invalid keychain blobs and returns empty string', () => {
    const staleStorage: SafeStorageLike = {
      isEncryptionAvailable: () => true,
      encryptString: (plain) => Buffer.from(plain, 'utf8'),
      decryptString: () => {
        throw new Error('Error while decrypting the ciphertext provided to safeStorage.decryptString')
      },
    }
    const encryptedByOldSign = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('old-key').toString('base64')}`
    expect(decryptSecret(encryptedByOldSign, staleStorage)).toBe('')
    const decryptedSettings = decryptAiSettingsSecrets(
      { provider: 'gemini', providers: { gemini: { apiKey: encryptedByOldSign, model: 'm' } } },
      staleStorage,
    )
    expect(decryptedSettings.providers.gemini.apiKey).toBe('')
  })
})
