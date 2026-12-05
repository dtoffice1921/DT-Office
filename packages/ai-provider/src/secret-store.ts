import { chmodSync, existsSync, mkdirSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'

export const ENCRYPTED_SECRET_PREFIX = 'enc:v1:'

export interface SafeStorageLike {
  isEncryptionAvailable(): boolean
  encryptString(plainText: string): Buffer
  decryptString(encrypted: Buffer): string
}

let testSafeStorageOverride: SafeStorageLike | null | undefined
let warnedFallback = false

export function setSafeStorageForTests(storage: SafeStorageLike | null | undefined): void {
  testSafeStorageOverride = storage
  warnedFallback = false
}

export function resolveElectronSafeStorage(): SafeStorageLike | null {
  if (testSafeStorageOverride !== undefined) return testSafeStorageOverride
  if (typeof process === 'undefined' || !process.versions?.electron) return null
  try {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const electron = require('electron') as {
      app?: { isReady?: () => boolean }
      safeStorage?: SafeStorageLike
    }
    // Never touch Electron safeStorage before app.whenReady()
    if (electron?.app?.isReady && !electron.app.isReady()) return null
    return electron?.safeStorage ?? null
  } catch {
    return null
  }
}

export function isEncryptedSecret(value: unknown): value is string {
  return typeof value === 'string' && value.startsWith(ENCRYPTED_SECRET_PREFIX)
}

export function encryptSecret(
  plaintext: string,
  storage: SafeStorageLike | null = resolveElectronSafeStorage(),
): string {
  if (!plaintext) return ''
  if (isEncryptedSecret(plaintext)) return plaintext
  if (storage?.isEncryptionAvailable()) {
    try {
      return `${ENCRYPTED_SECRET_PREFIX}${storage.encryptString(plaintext).toString('base64')}`
    } catch {
      /* fall through to fallback */
    }
  }
  if (!warnedFallback && typeof process !== 'undefined' && process.versions?.electron) {
    warnedFallback = true
    console.warn('[secret-store] electron.safeStorage unavailable; using restricted 0600 fallback')
  }
  return plaintext
}

export function decryptSecret(
  stored: unknown,
  storage: SafeStorageLike | null = resolveElectronSafeStorage(),
): string {
  if (typeof stored !== 'string' || !stored) return ''
  if (!isEncryptedSecret(stored)) return stored
  if (!storage?.isEncryptionAvailable()) return ''
  try {
    const buf = Buffer.from(stored.slice(ENCRYPTED_SECRET_PREFIX.length), 'base64')
    return storage.decryptString(buf)
  } catch {
    return ''
  }
}

function writeRestrictedJsonAtomic(filePath: string, data: unknown): void {
  mkdirSync(dirname(filePath), { recursive: true })
  const tmp = `${filePath}.tmp-${process.pid}-${Date.now()}`
  writeFileSync(tmp, JSON.stringify(data, null, 2), { encoding: 'utf8', mode: 0o600 })
  try {
    chmodSync(tmp, 0o600)
  } catch {}
  renameSync(tmp, filePath)
}

function transformSlotMap(
  slots: unknown,
  fn: (val: string) => string,
): { changed: boolean; next: unknown } {
  if (!slots || typeof slots !== 'object' || Array.isArray(slots)) {
    return { changed: false, next: slots }
  }
  let changed = false
  const out: Record<string, unknown> = {}
  for (const [id, rawCfg] of Object.entries(slots as Record<string, unknown>)) {
    if (rawCfg && typeof rawCfg === 'object' && !Array.isArray(rawCfg)) {
      const cfg = { ...(rawCfg as Record<string, unknown>) }
      if (typeof cfg.apiKey === 'string' && cfg.apiKey) {
        const transformed = fn(cfg.apiKey)
        if (transformed !== cfg.apiKey) changed = true
        cfg.apiKey = transformed
      }
      out[id] = cfg
    } else {
      out[id] = rawCfg
    }
  }
  return { changed, next: out }
}

function transformAiSettingsObject<T>(
  raw: T,
  fn: (val: string) => string,
): { changed: boolean; value: T } {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return { changed: false, value: raw }
  }
  const obj = { ...(raw as Record<string, unknown>) }
  let changed = false

  if (obj.providers) {
    const res = transformSlotMap(obj.providers, fn)
    if (res.changed) changed = true
    obj.providers = res.next
  }

  if (Array.isArray(obj.customEndpoints)) {
    obj.customEndpoints = obj.customEndpoints.map((entry) => {
      if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return entry
      const e = { ...(entry as Record<string, unknown>) }
      if (typeof e.apiKey === 'string' && e.apiKey) {
        const transformed = fn(e.apiKey)
        if (transformed !== e.apiKey) changed = true
        e.apiKey = transformed
      }
      return e
    })
  }

  if (obj.media && typeof obj.media === 'object' && !Array.isArray(obj.media)) {
    const media = { ...(obj.media as Record<string, unknown>) }
    const res = transformSlotMap(media.providers, fn)
    if (res.changed) changed = true
    media.providers = res.next
    obj.media = media
  }

  if (obj.search && typeof obj.search === 'object' && !Array.isArray(obj.search)) {
    const search = { ...(obj.search as Record<string, unknown>) }
    const res = transformSlotMap(search.providers, fn)
    if (res.changed) changed = true
    search.providers = res.next
    obj.search = search
  }

  return { changed, value: obj as T }
}

export function encryptAiSettingsSecrets<T>(
  raw: T,
  storage: SafeStorageLike | null = resolveElectronSafeStorage(),
): T {
  return transformAiSettingsObject(raw, (v) => encryptSecret(v, storage)).value
}

export function decryptAiSettingsSecrets<T>(
  raw: T,
  storage: SafeStorageLike | null = resolveElectronSafeStorage(),
): T {
  return transformAiSettingsObject(raw, (v) => decryptSecret(v, storage)).value
}

export function encryptKeyRecord(
  keys: Record<string, unknown> | undefined | null,
  storage: SafeStorageLike | null = resolveElectronSafeStorage(),
): { changed: boolean; next: Record<string, string> } {
  const next: Record<string, string> = {}
  let changed = false
  if (!keys || typeof keys !== 'object') return { changed: false, next }
  for (const [k, v] of Object.entries(keys)) {
    if (typeof v !== 'string') continue
    const trimmed = v.trim()
    if (!trimmed) {
      next[k] = ''
      continue
    }
    const enc = encryptSecret(trimmed, storage)
    if (enc !== v) changed = true
    next[k] = enc
  }
  return { changed, next }
}

export function decryptKeyRecord(
  keys: Record<string, unknown> | undefined | null,
  storage: SafeStorageLike | null = resolveElectronSafeStorage(),
): Record<string, string> {
  const next: Record<string, string> = {}
  if (!keys || typeof keys !== 'object') return next
  for (const [k, v] of Object.entries(keys)) {
    if (typeof v !== 'string') continue
    next[k] = decryptSecret(v.trim(), storage)
  }
  return next
}

function parseSimpleEnvValue(content: string, keyName: string): string {
  for (const line of content.split(/\r?\n/)) {
    const trimmed = line.trim()
    if (!trimmed || trimmed.startsWith('#')) continue
    const eqIdx = trimmed.indexOf('=')
    if (eqIdx === -1) continue
    if (trimmed.slice(0, eqIdx).trim() !== keyName) continue
    let val = trimmed.slice(eqIdx + 1).trim()
    if (
      (val.startsWith('"') && val.endsWith('"')) ||
      (val.startsWith("'") && val.endsWith("'"))
    ) {
      val = val.slice(1, -1)
    }
    if (val) return val
  }
  return ''
}

function stripEnvKey(content: string, keyName: string): { next: string; hadKey: boolean } {
  let hadKey = false
  const kept: string[] = []
  for (const line of content.split(/\r?\n/)) {
    const trimmed = line.trim()
    const eqIdx = trimmed.indexOf('=')
    if (trimmed && !trimmed.startsWith('#') && eqIdx !== -1 && trimmed.slice(0, eqIdx).trim() === keyName) {
      hadKey = true
      continue
    }
    kept.push(line)
  }
  return { next: kept.join('\n').trim(), hadKey }
}

export interface MigrateSecretsOptions {
  aiSettingsPaths: readonly string[]
  appSettingsPaths?: readonly string[]
  primaryAiSettingsPath: string
  legacyConfigPath?: string
  envPaths?: readonly string[]
  storage?: SafeStorageLike | null
}

export interface MigrateSecretsSummary {
  encryptedAvailable: boolean
  migratedAiSettings: number
  migratedAppSettings: number
  migratedLegacyConfig: boolean
  migratedEnvFiles: number
}

/**
 * Migrate plaintext API keys from `ai-settings.json`, `app-settings.json`,
 * `~/.pdf2word_config.json`, and `.env` into `safeStorage`-encrypted form and
 * remove the plaintext copies once encrypted. When `safeStorage` is
 * unavailable, leaves legacy fallback files intact rather than destroying keys.
 */
export function migrateLegacyPlaintextSecrets(
  options: MigrateSecretsOptions,
): MigrateSecretsSummary {
  const storage = options.storage ?? resolveElectronSafeStorage()
  const summary: MigrateSecretsSummary = {
    encryptedAvailable: Boolean(storage?.isEncryptionAvailable()),
    migratedAiSettings: 0,
    migratedAppSettings: 0,
    migratedLegacyConfig: false,
    migratedEnvFiles: 0,
  }
  if (!storage?.isEncryptionAvailable()) {
    return summary
  }

  const verifyCanRoundTrip = (plaintext: string): boolean => {
    const enc = encryptSecret(plaintext, storage)
    if (!isEncryptedSecret(enc)) return false
    return decryptSecret(enc, storage) === plaintext
  }

  for (const p of options.aiSettingsPaths) {
    if (!existsSync(p)) continue
    try {
      const original = JSON.parse(readFileSync(p, 'utf8')) as unknown
      const { changed, value } = transformAiSettingsObject(original, (v) => {
        if (!isEncryptedSecret(v) && !verifyCanRoundTrip(v)) {
          throw new Error('safeStorage round-trip check failed')
        }
        return encryptSecret(v, storage)
      })
      if (changed) {
        writeRestrictedJsonAtomic(p, value)
        // Read back from disk and verify decryption succeeds
        const readBack = JSON.parse(readFileSync(p, 'utf8')) as unknown
        const decryptedBack = decryptAiSettingsSecrets(readBack, storage)
        if (JSON.stringify(decryptedBack) !== JSON.stringify(decryptAiSettingsSecrets(original, storage))) {
          writeRestrictedJsonAtomic(p, original)
          continue
        }
        summary.migratedAiSettings += 1
      }
    } catch {}
  }

  for (const p of options.appSettingsPaths ?? []) {
    if (!existsSync(p)) continue
    try {
      const parsed = JSON.parse(readFileSync(p, 'utf8')) as Record<string, unknown>
      const fsRaw = parsed?.fileSearch
      if (!fsRaw || typeof fsRaw !== 'object' || Array.isArray(fsRaw)) continue
      const fsObj = { ...(fsRaw as Record<string, unknown>) }
      let changed = false
      const encryptVerifiedRecord = (rec: Record<string, unknown>) => {
        for (const v of Object.values(rec)) {
          if (typeof v === 'string' && v.trim() && !isEncryptedSecret(v.trim())) {
            if (!verifyCanRoundTrip(v.trim())) {
              throw new Error('safeStorage round-trip check failed')
            }
          }
        }
        return encryptKeyRecord(rec, storage)
      }
      if (fsObj.keys && typeof fsObj.keys === 'object' && !Array.isArray(fsObj.keys)) {
        const res = encryptVerifiedRecord(fsObj.keys as Record<string, unknown>)
        if (res.changed) {
          fsObj.keys = res.next
          changed = true
        }
      }
      if (fsObj.jevKeys && typeof fsObj.jevKeys === 'object' && !Array.isArray(fsObj.jevKeys)) {
        const res = encryptVerifiedRecord(fsObj.jevKeys as Record<string, unknown>)
        if (res.changed) {
          fsObj.jevKeys = res.next
          changed = true
        }
      }
      if (changed) {
        writeRestrictedJsonAtomic(p, { ...parsed, fileSearch: fsObj })
        summary.migratedAppSettings += 1
      }
    } catch {}
  }

  const persistGeminiKeyToPrimary = (plaintextKey: string, model?: string): boolean => {
    const cleanKey = plaintextKey.trim()
    if (!cleanKey) return false
    try {
      let existing: Record<string, unknown> = {}
      if (existsSync(options.primaryAiSettingsPath)) {
        existing = JSON.parse(readFileSync(options.primaryAiSettingsPath, 'utf8')) as Record<
          string,
          unknown
        >
      }
      const providers =
        existing.providers && typeof existing.providers === 'object' && !Array.isArray(existing.providers)
          ? { ...(existing.providers as Record<string, unknown>) }
          : {}
      const gemini =
        providers.gemini && typeof providers.gemini === 'object' && !Array.isArray(providers.gemini)
          ? { ...(providers.gemini as Record<string, unknown>) }
          : {}
      const hadExistingKey = typeof gemini.apiKey === 'string' && gemini.apiKey.trim().length > 0
      if (!hadExistingKey) {
        const encrypted = encryptSecret(cleanKey, storage)
        if (!isEncryptedSecret(encrypted)) return false
        gemini.apiKey = encrypted
      }
      if (model && (!gemini.model || typeof gemini.model !== 'string' || !gemini.model.trim())) {
        gemini.model = model
      }
      providers.gemini = gemini
      writeRestrictedJsonAtomic(options.primaryAiSettingsPath, { ...existing, providers })

      // Read back from disk and verify decryption succeeds before deleting plaintext
      const readBack = JSON.parse(readFileSync(options.primaryAiSettingsPath, 'utf8')) as {
        providers?: { gemini?: { apiKey?: unknown } }
      }
      const storedKey = readBack?.providers?.gemini?.apiKey
      if (!isEncryptedSecret(storedKey)) return false
      const verified = decryptSecret(storedKey, storage)
      if (!verified) return false
      if (!hadExistingKey && verified !== cleanKey) return false
      return true
    } catch {
      return false
    }
  }

  if (options.legacyConfigPath && existsSync(options.legacyConfigPath)) {
    try {
      const legacy = JSON.parse(readFileSync(options.legacyConfigPath, 'utf8')) as Record<
        string,
        unknown
      >
      const rawKey = typeof legacy?.api_key === 'string' ? legacy.api_key.trim() : ''
      if (rawKey && persistGeminiKeyToPrimary(rawKey)) {
        delete legacy.api_key
        if (Object.keys(legacy).length === 0) {
          unlinkSync(options.legacyConfigPath)
        } else {
          writeRestrictedJsonAtomic(options.legacyConfigPath, legacy)
        }
        summary.migratedLegacyConfig = true
      }
    } catch {}
  }

  for (const envPath of options.envPaths ?? []) {
    if (!existsSync(envPath)) continue
    try {
      const content = readFileSync(envPath, 'utf8')
      const key = parseSimpleEnvValue(content, 'GEMINI_API_KEY')
      const model = parseSimpleEnvValue(content, 'GEMINI_MODEL') || undefined
      if (!key) continue
      if (persistGeminiKeyToPrimary(key, model)) {
        const { next, hadKey } = stripEnvKey(content, 'GEMINI_API_KEY')
        if (hadKey) {
          if (!next) {
            unlinkSync(envPath)
          } else {
            writeFileSync(envPath, `${next}\n`, { encoding: 'utf8', mode: 0o600 })
          }
          summary.migratedEnvFiles += 1
        }
      }
    } catch {}
  }

  return summary
}

/** Convenience helper for Electron apps to enforce 0600 mode when writing settings files. */
export function hardenSettingsFilePermissions(filePath: string): void {
  try {
    if (existsSync(filePath)) chmodSync(filePath, 0o600)
  } catch {}
}

export function defaultUserConfigRoots(homeDir: string, platform = process.platform): {
  appDataBase: string
  aiSettingsPaths: string[]
  appSettingsPaths: string[]
  primaryAiSettingsPath: string
  legacyConfigPath: string
} {
  const appDataBase =
    platform === 'win32'
      ? process.env.APPDATA || join(homeDir, 'AppData', 'Roaming')
      : platform === 'linux'
        ? process.env.XDG_CONFIG_HOME || join(homeDir, '.config')
        : join(homeDir, 'Library', 'Application Support')
  const appDirs = ['DT Office', 'GenOffice', 'GenOffice-Dev']
  return {
    appDataBase,
    aiSettingsPaths: appDirs.map((d) => join(appDataBase, d, 'ai-settings.json')),
    appSettingsPaths: appDirs.map((d) => join(appDataBase, d, 'app-settings.json')),
    primaryAiSettingsPath: join(appDataBase, 'DT Office', 'ai-settings.json'),
    legacyConfigPath: join(homeDir, '.pdf2word_config.json'),
  }
}
