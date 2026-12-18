import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import {
  CLI_ENCRYPTED_KEY_HINT,
  ENCRYPTED_SECRET_PREFIX,
  MASKED_SECRET_SENTINEL,
  SecretCipherError,
  decryptAiSettingsSecrets,
  decryptAiSettingsSecretsWithReport,
  decryptKeyRecordWithReport,
  decryptSecret,
  encryptAiSettingsSecrets,
  encryptSecret,
  getRegisteredSecretCipher,
  getResolvedAiSettingsFromFile,
  hydrateMaskedAiSettings,
  hydrateMaskedKeyRecord,
  isEncryptedSecret,
  isMaskedSecretValue,
  maskAiSettingsForIpc,
  maskKeyRecordForIpc,
  maskSecretForDisplay,
  migrateLegacyPlaintextSecrets,
  prepareAiSettingsForSave,
  prepareKeyRecordForSave,
  readDecryptedAiSettingsFile,
  registerSecretCipher,
  saveSanitizedAiSettingsToFile,
  setSafeStorageForTests,
  tryDecryptSecret,
  type SafeStorageLike,
  type SecretCipher,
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
      customEndpoints: [
        { id: 'c1', name: 'C1', baseUrl: 'https://x.test', apiKey: 'cust-key', model: 'm' },
      ],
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
    const appDir = join(base, 'DTOffice')
    mkdirSync(appDir, { recursive: true })
    const aiSettingsPath = join(appDir, 'ai-settings.json')
    const appSettingsPath = join(appDir, 'app-settings.json')
    const legacyConfigPath = join(base, '.pdf2word_config.json')
    const envPath = join(appDir, '.env')
    const storage = makeMockSafeStorage(true)

    writeFileSync(
      aiSettingsPath,
      JSON.stringify({
        provider: 'openai',
        providers: { openai: { apiKey: 'sk-openai-123', model: 'gpt-5' } },
      }),
    )
    writeFileSync(
      appSettingsPath,
      JSON.stringify({
        fileSearch: { rerank: true, endpoint: 'openrouter', keys: { openrouter: 'or-key-123' } },
      }),
    )
    writeFileSync(legacyConfigPath, JSON.stringify({ api_key: 'legacy-gem-key' }))
    writeFileSync(envPath, 'GEMINI_API_KEY=legacy-gem-key\nGEMINI_MODEL=gemini-3.5-flash\n')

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
    writeFileSync(
      aiSettingsPath,
      JSON.stringify({ provider: 'gemini', providers: { gemini: { apiKey: 'keep-ai' } } }),
    )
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
        throw new Error(
          'Error while decrypting the ciphertext provided to safeStorage.decryptString',
        )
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

  it('supports registerSecretCipher injection and clears cleanly on null', () => {
    const cipher: SecretCipher = {
      isAvailable: () => true,
      encryptString: (plain) => Buffer.from(`SEALED:${plain}`, 'utf8'),
      decryptString: (buf) => {
        const s = buf.toString('utf8')
        if (!s.startsWith('SEALED:')) throw new Error('bad payload')
        return s.slice('SEALED:'.length)
      },
    }
    registerSecretCipher(cipher)
    expect(getRegisteredSecretCipher()).not.toBeNull()
    const enc = encryptSecret('sk-injected-secret')
    expect(isEncryptedSecret(enc)).toBe(true)
    expect(decryptSecret(enc)).toBe('sk-injected-secret')

    registerSecretCipher(null)
    expect(getRegisteredSecretCipher()).toBeNull()
    const res = tryDecryptSecret(enc)
    expect(res.ok).toBe(false)
    expect(res.value).toBe('')
    expect(res.code).toBe('SECRET_CIPHER_UNREGISTERED')
    expect(res.error).toBeInstanceOf(SecretCipherError)
    expect(res.error?.message).toContain(CLI_ENCRYPTED_KEY_HINT)
  })

  it('returns explicit error codes for unavailable, throwing, and invalid cipher results without erasing encrypted payloads', () => {
    const sealed = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('secret').toString('base64')}`

    registerSecretCipher({
      isAvailable: () => false,
      encryptString: () => Buffer.from('x'),
      decryptString: () => 'x',
    })
    const unavailableRes = tryDecryptSecret(sealed)
    expect(unavailableRes.ok).toBe(false)
    expect(unavailableRes.value).toBe('')
    expect(unavailableRes.code).toBe('SECRET_CIPHER_UNAVAILABLE')
    // Must never overwrite existing encrypted secrets when cipher is unavailable
    expect(encryptSecret(sealed)).toBe(sealed)

    registerSecretCipher({
      isAvailable: () => true,
      encryptString: () => {
        throw new Error('encrypt boom')
      },
      decryptString: () => {
        throw new Error('decrypt boom')
      },
    })
    const failedRes = tryDecryptSecret(sealed)
    expect(failedRes.ok).toBe(false)
    expect(failedRes.value).toBe('')
    expect(failedRes.code).toBe('SECRET_DECRYPT_FAILED')
    // Fallback leaves plaintext when encryptString throws
    expect(encryptSecret('raw-fallback')).toBe('raw-fallback')

    // Invalid (empty or non-string) decrypt return values must fail explicitly
    registerSecretCipher({
      isAvailable: () => true,
      encryptString: (p) => Buffer.from(p),
      decryptString: () => '',
    })
    const emptyRes = tryDecryptSecret(sealed)
    expect(emptyRes.ok).toBe(false)
    expect(emptyRes.value).toBe('')
    expect(emptyRes.code).toBe('SECRET_INVALID_RESULT')

    registerSecretCipher({
      isAvailable: () => true,
      encryptString: (p) => Buffer.from(p),
      decryptString: () => 123 as unknown as string,
    })
    const badTypeRes = tryDecryptSecret(sealed)
    expect(badTypeRes.ok).toBe(false)
    expect(badTypeRes.value).toBe('')
    expect(badTypeRes.code).toBe('SECRET_INVALID_RESULT')

    const report = decryptAiSettingsSecretsWithReport({
      provider: 'gemini',
      providers: { gemini: { apiKey: sealed, model: 'm' } },
    })
    expect(report.value.providers.gemini.apiKey).toBe('')
    expect(report.errors.map((e) => e.code)).toEqual(['SECRET_INVALID_RESULT'])
  })

  it('never deletes plaintext or writes plaintext over encrypted data when cipher is unregistered, throws, or fails round-trip', () => {
    const base = mkdtempSync(join(tmpdir(), 'secret-unreg-'))
    const aiSettingsPath = join(base, 'ai-settings.json')
    const legacyConfigPath = join(base, '.pdf2word_config.json')
    const envPath = join(base, '.env')
    const alreadyEncrypted = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('sealed-existing').toString('base64')}`

    writeFileSync(
      aiSettingsPath,
      JSON.stringify({
        provider: 'gemini',
        providers: { gemini: { apiKey: alreadyEncrypted }, openai: { apiKey: 'plain-openai' } },
      }),
    )
    writeFileSync(legacyConfigPath, JSON.stringify({ api_key: 'keep-legacy' }))
    writeFileSync(envPath, 'GEMINI_API_KEY=keep-env\n', { mode: 0o600 })

    try {
      // Unregistered cipher: must leave encrypted entries & legacy files completely intact
      registerSecretCipher(null)
      const unregSummary = migrateLegacyPlaintextSecrets({
        aiSettingsPaths: [aiSettingsPath],
        primaryAiSettingsPath: aiSettingsPath,
        legacyConfigPath,
        envPaths: [envPath],
      })
      expect(unregSummary.encryptedAvailable).toBe(false)
      expect(unregSummary.migratedAiSettings).toBe(0)
      expect(unregSummary.migratedLegacyConfig).toBe(false)
      expect(unregSummary.migratedEnvFiles).toBe(0)
      expect(JSON.parse(readFileSync(aiSettingsPath, 'utf8')).providers.gemini.apiKey).toBe(
        alreadyEncrypted,
      )
      expect(existsSync(legacyConfigPath)).toBe(true)

      // Cipher returning corrupted round-trip value: must refuse migration & keep 0600 env
      registerSecretCipher({
        isAvailable: () => true,
        encryptString: (plain) => Buffer.from(plain, 'utf8'),
        decryptString: () => 'corrupted-mismatch',
      })
      const badRoundTrip = migrateLegacyPlaintextSecrets({
        aiSettingsPaths: [aiSettingsPath],
        primaryAiSettingsPath: aiSettingsPath,
        legacyConfigPath,
        envPaths: [envPath],
      })
      expect(badRoundTrip.migratedAiSettings).toBe(0)
      expect(badRoundTrip.migratedLegacyConfig).toBe(false)
      expect(badRoundTrip.migratedEnvFiles).toBe(0)
      expect(JSON.parse(readFileSync(aiSettingsPath, 'utf8')).providers.gemini.apiKey).toBe(
        alreadyEncrypted,
      )
      expect(JSON.parse(readFileSync(aiSettingsPath, 'utf8')).providers.openai.apiKey).toBe(
        'plain-openai',
      )
      expect(readFileSync(envPath, 'utf8')).toContain('GEMINI_API_KEY=keep-env')
      if (process.platform !== 'win32') {
        expect(statSync(envPath).mode & 0o777).toBe(0o600)
      }
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })

  it('allows idempotent multiple registerSecretCipher calls across modules without throwing or leaking state', () => {
    const c1: SecretCipher = {
      isAvailable: () => true,
      encryptString: (p) => Buffer.from(`V1:${p}`, 'utf8'),
      decryptString: (b) => {
        const s = b.toString('utf8')
        if (!s.startsWith('V1:')) throw new Error('v1 mismatch')
        return s.slice(3)
      },
    }
    const c2: SecretCipher = {
      isAvailable: () => true,
      encryptString: (p) => Buffer.from(`V2:${p}`, 'utf8'),
      decryptString: (b) => {
        const s = b.toString('utf8')
        if (!s.startsWith('V2:')) throw new Error('v2 mismatch')
        return s.slice(3)
      },
    }

    expect(() => registerSecretCipher(c1)).not.toThrow()
    expect(() => registerSecretCipher(c1)).not.toThrow()
    const sealed = encryptSecret('key-1')
    expect(decryptSecret(sealed)).toBe('key-1')

    expect(() => registerSecretCipher(c2)).not.toThrow()
    expect(decryptSecret(sealed)).toBe('')
    const sealed2 = encryptSecret('key-2')
    expect(decryptSecret(sealed2)).toBe('key-2')
  })

  it('preserves undecryptable enc:v1 keys in ai-settings.json and app-settings keys when saving unrelated settings', () => {
    const oldKeyBlob = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('OLD_SIGN_KEY').toString('base64')}`
    const oldCustomBlob = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('OLD_CUSTOM').toString('base64')}`
    const oldMediaBlob = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('OLD_MEDIA').toString('base64')}`
    const oldSearchBlob = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('OLD_SEARCH').toString('base64')}`

    // Simulate ad-hoc update where existing cipher cannot decrypt old blobs
    const newCipher: SecretCipher = {
      isAvailable: () => true,
      encryptString: (p) => Buffer.from(`NEW:${p}`, 'utf8'),
      decryptString: (b) => {
        const s = b.toString('utf8')
        if (!s.startsWith('NEW:')) throw new Error('Keychain ACL changed')
        return s.slice(4)
      },
    }
    registerSecretCipher(newCipher)

    const onDiskAi = {
      provider: 'gemini',
      providers: {
        gemini: { apiKey: oldKeyBlob, model: 'gemini-3.5-flash' },
        openai: {
          apiKey: `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('NEW:ok-openai').toString('base64')}`,
          model: 'gpt-5',
        },
      },
      customEndpoints: [
        { id: 'ep-1', name: 'Local', baseUrl: 'https://x.test', apiKey: oldCustomBlob, model: 'm' },
      ],
      media: {
        imageProvider: 'gemini',
        providers: { gemini: { apiKey: oldMediaBlob, imageModel: 'imagen-3', analysisModel: '' } },
      },
      search: {
        provider: 'serper',
        providers: { serper: { apiKey: oldSearchBlob } },
      },
    }

    const report = decryptAiSettingsSecretsWithReport(onDiskAi)
    expect(report.failedSlots).toEqual([
      'providers.gemini',
      'customEndpoints.ep-1',
      'media.providers.gemini',
      'search.providers.serper',
    ])
    expect(report.value.providers.gemini.apiKey).toBe('')
    expect(report.value.providers.openai.apiKey).toBe('ok-openai')

    // User changes model & replaces ONLY search key, leaving other unreadable slots blank
    const edited = {
      ...report.value,
      providers: {
        ...report.value.providers,
        gemini: { ...report.value.providers.gemini, model: 'gemini-3.8-flash', apiKey: '' },
      },
      search: {
        provider: 'serper',
        providers: { serper: { apiKey: 'brand-new-serper-key' } },
      },
    }
    const saved = prepareAiSettingsForSave(edited, onDiskAi)
    expect(saved.providers.gemini.apiKey).toBe(oldKeyBlob)
    expect(saved.providers.gemini.model).toBe('gemini-3.8-flash')
    expect(saved.customEndpoints[0]!.apiKey).toBe(oldCustomBlob)
    expect(saved.media.providers.gemini.apiKey).toBe(oldMediaBlob)
    expect(decryptSecret(saved.providers.openai.apiKey)).toBe('ok-openai')
    expect(decryptSecret(saved.search.providers.serper.apiKey)).toBe('brand-new-serper-key')

    // App-settings fileSearch.keys & jevKeys preservation when toggling rerank / changing endpoint
    const onDiskKeys = {
      openrouter: oldKeyBlob,
      openai: `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('NEW:sk-fs').toString('base64')}`,
    }
    const keyReport = decryptKeyRecordWithReport(onDiskKeys)
    expect(keyReport.failedKeys).toEqual(['openrouter'])
    expect(keyReport.next.openrouter).toBe('')
    expect(keyReport.next.openai).toBe('sk-fs')

    const savedKeys = prepareKeyRecordForSave(
      { openrouter: '', openai: 'sk-fs', tavily: 'tv-new' },
      onDiskKeys,
    )
    expect(savedKeys.openrouter).toBe(oldKeyBlob)
    expect(decryptSecret(savedKeys.openai)).toBe('sk-fs')
    expect(decryptSecret(savedKeys.tavily)).toBe('tv-new')
  })

  it('keeps unreadable enc:v1 key on disk intact when standalone getResolvedAiSettingsFromFile + saveSanitizedAiSettingsToFile saves another setting', () => {
    const dir = mkdtempSync(join(tmpdir(), 'genoffice-standalone-settings-'))
    const filePath = join(dir, 'ai-settings.json')
    const unreadableBlob = `${ENCRYPTED_SECRET_PREFIX}${Buffer.from('OTHER_SIGNER:secret').toString('base64')}`

    const currentCipher: SecretCipher = {
      isAvailable: () => true,
      encryptString: (p) => Buffer.from(`CUR:${p}`, 'utf8'),
      decryptString: (b) => {
        const s = b.toString('utf8')
        if (!s.startsWith('CUR:')) throw new Error('SECRET_DECRYPT_FAILED')
        return s.slice(4)
      },
    }
    registerSecretCipher(currentCipher)

    writeFileSync(
      filePath,
      JSON.stringify({
        provider: 'gemini',
        maxOutputTokens: 4096,
        providers: {
          gemini: { apiKey: unreadableBlob, model: 'gemini-3.5-flash' },
        },
      }),
      { mode: 0o600 },
    )

    try {
      const readReport = readDecryptedAiSettingsFile(filePath)
      expect(readReport.failedSlots).toEqual(['providers.gemini'])

      // Simulate standalone UI reading settings (unreadable key becomes empty string in UI)
      const resolved = getResolvedAiSettingsFromFile(filePath)
      expect(resolved.providers.gemini.apiKey).toBe('')

      // User changes an unrelated field (maxOutputTokens) and saves through standalone handler helper
      const saveRes = saveSanitizedAiSettingsToFile(filePath, {
        ...resolved,
        maxOutputTokens: 16384,
      })
      expect(saveRes.ok).toBe(true)

      const persisted = JSON.parse(readFileSync(filePath, 'utf8')) as {
        maxOutputTokens: number
        providers: { gemini: { apiKey: string; model: string } }
      }
      expect(persisted.maxOutputTokens).toBe(16384)
      expect(persisted.providers.gemini.apiKey).toBe(unreadableBlob)
      if (process.platform !== 'win32') {
        expect(statSync(filePath).mode & 0o777).toBe(0o600)
      }

      // Now user explicitly enters a replacement key
      const replaced = saveSanitizedAiSettingsToFile(filePath, {
        ...resolved,
        providers: {
          ...resolved.providers,
          gemini: { ...resolved.providers.gemini, apiKey: 'AIza-new-key' },
        },
      })
      expect(replaced.ok).toBe(true)
      const encryptedAfter = JSON.parse(readFileSync(filePath, 'utf8')).providers.gemini
        .apiKey as string
      expect(encryptedAfter.startsWith(ENCRYPTED_SECRET_PREFIX)).toBe(true)
      expect(encryptedAfter).not.toBe(unreadableBlob)
      expect(decryptSecret(encryptedAfter)).toBe('AIza-new-key')
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('masks secrets for IPC and preserves/hydrates existing encrypted keys across saves', () => {
    const dir = mkdtempSync(join(tmpdir(), 'genoffice-masked-ipc-'))
    const filePath = join(dir, 'ai-settings.json')
    const storage = makeMockSafeStorage(true)
    registerSecretCipher(storage)
    const prevEnvKey = process.env.GEMINI_API_KEY
    delete process.env.GEMINI_API_KEY

    try {
      const initialSave = saveSanitizedAiSettingsToFile(
        filePath,
        {
          provider: 'gemini',
          maxOutputTokens: 4096,
          providers: {
            gemini: { apiKey: 'AIzaSyRealSecret9876', model: 'gemini-3.5-flash' },
            openai: { apiKey: 'ab', model: 'gpt-5' },
          },
          customEndpoints: [
            {
              id: 'c1',
              name: 'Custom',
              baseUrl: 'https://x.test',
              apiKey: 'sk-custom-5432',
              model: 'm',
            },
          ],
        },
        storage,
      )
      expect(initialSave.ok).toBe(true)

      const resolved = getResolvedAiSettingsFromFile(filePath, storage)
      const masked = maskAiSettingsForIpc(resolved)
      expect(masked.providers.gemini.apiKey).toBe('••••9876')
      expect(masked.providers.openai.apiKey).toBe(MASKED_SECRET_SENTINEL)
      expect(masked.customEndpoints?.[0]!.apiKey).toBe('••••5432')
      expect(isMaskedSecretValue(masked.providers.gemini.apiKey)).toBe(true)
      expect(isMaskedSecretValue(MASKED_SECRET_SENTINEL)).toBe(true)
      expect(isMaskedSecretValue('AIzaSyRealSecret9876')).toBe(false)
      expect(maskSecretForDisplay('')).toBe('')

      // Saving masked payload with an unrelated edit preserves real encrypted secrets on disk
      const resave = saveSanitizedAiSettingsToFile(
        filePath,
        { ...masked, maxOutputTokens: 8192 },
        storage,
      )
      expect(resave.ok).toBe(true)
      if (resave.ok) {
        expect(resave.settings.providers.gemini.apiKey).toBe('AIzaSyRealSecret9876')
      }
      expect(process.env.GEMINI_API_KEY).toBe('AIzaSyRealSecret9876')

      const reRead = getResolvedAiSettingsFromFile(filePath, storage)
      expect(reRead.maxOutputTokens).toBe(8192)
      expect(reRead.providers.gemini.apiKey).toBe('AIzaSyRealSecret9876')
      expect(reRead.providers.openai.apiKey).toBe('ab')
      expect(reRead.customEndpoints?.[0]!.apiKey).toBe('sk-custom-5432')

      // Forged masked value with no on-disk key does not persist bullet characters
      const hydratedMissing = hydrateMaskedAiSettings(
        { providers: { anthropic: { apiKey: '••••9999', model: 'claude' } } },
        reRead,
      )
      expect(hydratedMissing.providers.anthropic.apiKey).toBe('')

      // Key-record masking + preservation
      const onDiskKeys = {
        serper: encryptSecret('serp-1234', storage),
        tavily: encryptSecret('tav-5678', storage),
      }
      const maskedKeys = maskKeyRecordForIpc({ serper: 'serp-1234', tavily: 'tav-5678' })
      expect(maskedKeys).toEqual({ serper: '••••1234', tavily: '••••5678' })
      const savedKeys = prepareKeyRecordForSave(
        { serper: '••••1234', tavily: 'new-tav-9999' },
        onDiskKeys,
        storage,
      )
      expect(decryptSecret(savedKeys.serper, storage)).toBe('serp-1234')
      expect(decryptSecret(savedKeys.tavily, storage)).toBe('new-tav-9999')
      expect(
        hydrateMaskedKeyRecord(
          { serper: '••••1234', missing: '••••0000' },
          { serper: 'serp-1234' },
        ),
      ).toEqual({ serper: 'serp-1234', missing: '' })
    } finally {
      if (prevEnvKey === undefined) delete process.env.GEMINI_API_KEY
      else process.env.GEMINI_API_KEY = prevEnvKey
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
