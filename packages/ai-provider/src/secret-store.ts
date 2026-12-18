import {
  chmodSync,
  existsSync,
  mkdirSync,
  readFileSync,
  renameSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { dirname, join } from 'node:path'

import { randomUUID } from 'node:crypto'
import { appEnvPath } from './app-env'
import { sanitizeAiSettings } from './ai-settings-guard'
import { activeProvider, defaultAiSettings, resolveAiSettings } from './providers'
import type { AiSettings, LegacyAiSettings } from './types'

export const ENCRYPTED_SECRET_PREFIX = 'enc:v1:'
export const MASKED_SECRET_SENTINEL = '\u2022'.repeat(8)

const MASKED_SECRET_PATTERN = /^(?:\u2022{8,}|\u2022{4}[^\u2022]{1,4})$/

/** Return true when `value` is a masked IPC sentinel (never a real secret to persist). */
export function isMaskedSecretValue(value: unknown): boolean {
  if (typeof value !== 'string') return false
  const trimmed = value.trim()
  return trimmed.length > 0 && MASKED_SECRET_PATTERN.test(trimmed)
}

/** Mask a plaintext secret for display/IPC (preserves truthy >=8 char shape without exposing secret). */
export function maskSecretForDisplay(secret: string): string {
  const trimmed = secret.trim()
  if (!trimmed) return ''
  if (isMaskedSecretValue(trimmed)) return trimmed
  if (trimmed.length <= 4) return MASKED_SECRET_SENTINEL
  return `${'\u2022'.repeat(4)}${trimmed.slice(-4)}`
}

/** Host-provided cipher (e.g. Electron safeStorage) registered once after app.whenReady(). */
export interface SecretCipher {
  isAvailable(): boolean
  encryptString(plainText: string): Buffer
  decryptString(encrypted: Buffer): string
}

export interface SafeStorageLike {
  isEncryptionAvailable(): boolean
  encryptString(plainText: string): Buffer
  decryptString(encrypted: Buffer): string
}

export type SecretDecryptErrorCode =
  | 'SECRET_CIPHER_UNREGISTERED'
  | 'SECRET_CIPHER_UNAVAILABLE'
  | 'SECRET_DECRYPT_FAILED'
  | 'SECRET_INVALID_RESULT'

export class SecretCipherError extends Error {
  readonly code: SecretDecryptErrorCode

  constructor(code: SecretDecryptErrorCode, message: string, options?: { cause?: unknown }) {
    super(message, options)
    this.name = 'SecretCipherError'
    this.code = code
  }
}

export interface DecryptSecretResult {
  ok: boolean
  value: string
  encrypted: boolean
  code?: SecretDecryptErrorCode
  error?: SecretCipherError
}

export const CLI_ENCRYPTED_KEY_HINT =
  'khóa API được mã hóa bởi DTOffice; hãy đặt biến môi trường GEMINI_API_KEY hoặc chạy qua DTOffice'

let registeredCipher: SafeStorageLike | null = null
let warnedFallback = false

function normalizeCipher(
  cipher: SecretCipher | SafeStorageLike | null | undefined,
): SafeStorageLike | null {
  if (!cipher) return null
  if ('isAvailable' in cipher && typeof cipher.isAvailable === 'function') {
    return {
      isEncryptionAvailable: () => {
        try {
          return Boolean(cipher.isAvailable())
        } catch {
          return false
        }
      },
      encryptString: (plainText: string) => cipher.encryptString(plainText),
      decryptString: (encrypted: Buffer) => cipher.decryptString(encrypted),
    }
  }
  if ('isEncryptionAvailable' in cipher && typeof cipher.isEncryptionAvailable === 'function') {
    return cipher
  }
  return null
}

/** Register the process-wide secret cipher backend (pass null to clear). */
export function registerSecretCipher(cipher: SecretCipher | SafeStorageLike | null): void {
  registeredCipher = normalizeCipher(cipher)
  warnedFallback = false
}

export function setSafeStorageForTests(
  storage: SafeStorageLike | SecretCipher | null | undefined,
): void {
  registerSecretCipher(storage ?? null)
}

export function getRegisteredSecretCipher(): SafeStorageLike | null {
  return registeredCipher
}

export function isEncryptedSecret(value: unknown): value is string {
  return typeof value === 'string' && value.startsWith(ENCRYPTED_SECRET_PREFIX)
}

export function encryptSecret(
  plaintext: string,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): string {
  if (!plaintext) return ''
  if (isEncryptedSecret(plaintext)) return plaintext
  const cipher = normalizeCipher(storage)
  if (cipher?.isEncryptionAvailable()) {
    try {
      const encrypted = cipher.encryptString(plaintext)
      if (Buffer.isBuffer(encrypted) && encrypted.length > 0) {
        return `${ENCRYPTED_SECRET_PREFIX}${encrypted.toString('base64')}`
      }
    } catch {
      /* fall through to fallback */
    }
  }
  if (!warnedFallback && cipher !== null) {
    warnedFallback = true
    console.warn('[secret-store] secret cipher unavailable; using restricted 0600 fallback')
  }
  return plaintext
}

/**
 * Decrypt a stored secret string without throwing, returning an explicit error
 * code (`SECRET_CIPHER_UNREGISTERED`, `SECRET_CIPHER_UNAVAILABLE`,
 * `SECRET_DECRYPT_FAILED`, or `SECRET_INVALID_RESULT`) when an `enc:v1:...`
 * payload cannot be decrypted.
 */
export function tryDecryptSecret(
  stored: unknown,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): DecryptSecretResult {
  if (typeof stored !== 'string' || !stored) {
    return { ok: true, value: '', encrypted: false }
  }
  if (!isEncryptedSecret(stored)) {
    return { ok: true, value: stored, encrypted: false }
  }
  const cipher = normalizeCipher(storage)
  if (!cipher) {
    return {
      ok: false,
      value: '',
      encrypted: true,
      code: 'SECRET_CIPHER_UNREGISTERED',
      error: new SecretCipherError(
        'SECRET_CIPHER_UNREGISTERED',
        `[SECRET_CIPHER_UNREGISTERED] ${CLI_ENCRYPTED_KEY_HINT}`,
      ),
    }
  }
  if (!cipher.isEncryptionAvailable()) {
    return {
      ok: false,
      value: '',
      encrypted: true,
      code: 'SECRET_CIPHER_UNAVAILABLE',
      error: new SecretCipherError(
        'SECRET_CIPHER_UNAVAILABLE',
        `[SECRET_CIPHER_UNAVAILABLE] ${CLI_ENCRYPTED_KEY_HINT}`,
      ),
    }
  }
  try {
    const buf = Buffer.from(stored.slice(ENCRYPTED_SECRET_PREFIX.length), 'base64')
    const decrypted = cipher.decryptString(buf)
    if (typeof decrypted !== 'string' || decrypted.length === 0) {
      return {
        ok: false,
        value: '',
        encrypted: true,
        code: 'SECRET_INVALID_RESULT',
        error: new SecretCipherError(
          'SECRET_INVALID_RESULT',
          'Secret cipher returned an empty or non-string value.',
        ),
      }
    }
    return { ok: true, value: decrypted, encrypted: true }
  } catch (err) {
    return {
      ok: false,
      value: '',
      encrypted: true,
      code: 'SECRET_DECRYPT_FAILED',
      error: new SecretCipherError(
        'SECRET_DECRYPT_FAILED',
        `Secret cipher failed to decrypt value: ${err instanceof Error ? err.message : String(err)}`,
        { cause: err },
      ),
    }
  }
}

export function decryptSecret(
  stored: unknown,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): string {
  return tryDecryptSecret(stored, storage).value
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
  prefix: string,
  fn: (val: string, slotPath: string) => string,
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
        const transformed = fn(cfg.apiKey, `${prefix}.${id}`)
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
  fn: (val: string, slotPath: string) => string,
): { changed: boolean; value: T } {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return { changed: false, value: raw }
  }
  const obj = { ...(raw as Record<string, unknown>) }
  let changed = false

  if (obj.providers) {
    const res = transformSlotMap(obj.providers, 'providers', fn)
    if (res.changed) changed = true
    obj.providers = res.next
  }

  if (Array.isArray(obj.customEndpoints)) {
    obj.customEndpoints = obj.customEndpoints.map((entry, idx) => {
      if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return entry
      const e = { ...(entry as Record<string, unknown>) }
      if (typeof e.apiKey === 'string' && e.apiKey) {
        const id = typeof e.id === 'string' && e.id ? e.id : String(idx)
        const transformed = fn(e.apiKey, `customEndpoints.${id}`)
        if (transformed !== e.apiKey) changed = true
        e.apiKey = transformed
      }
      return e
    })
  }

  if (obj.media && typeof obj.media === 'object' && !Array.isArray(obj.media)) {
    const media = { ...(obj.media as Record<string, unknown>) }
    const res = transformSlotMap(media.providers, 'media.providers', fn)
    if (res.changed) changed = true
    media.providers = res.next
    obj.media = media
  }

  if (obj.search && typeof obj.search === 'object' && !Array.isArray(obj.search)) {
    const search = { ...(obj.search as Record<string, unknown>) }
    const res = transformSlotMap(search.providers, 'search.providers', fn)
    if (res.changed) changed = true
    search.providers = res.next
    obj.search = search
  }

  return { changed, value: obj as T }
}

export function encryptAiSettingsSecrets<T>(
  raw: T,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): T {
  const cipher = normalizeCipher(storage)
  return transformAiSettingsObject(raw, (v) => encryptSecret(v, cipher)).value
}

export function decryptAiSettingsSecrets<T>(
  raw: T,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): T {
  const cipher = normalizeCipher(storage)
  return transformAiSettingsObject(raw, (v) => decryptSecret(v, cipher)).value
}

export function decryptAiSettingsSecretsWithReport<T>(
  raw: T,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): { value: T; errors: SecretCipherError[]; failedSlots: string[] } {
  const cipher = normalizeCipher(storage)
  const errors: SecretCipherError[] = []
  const failedSlots: string[] = []
  const { value } = transformAiSettingsObject(raw, (v, slotPath) => {
    const res = tryDecryptSecret(v, cipher)
    if (!res.ok && res.error) {
      errors.push(res.error)
      failedSlots.push(slotPath)
    }
    return res.value
  })
  return { value, errors, failedSlots }
}

function collectAiSettingsSlotValues(raw: unknown): Map<string, string> {
  const slots = new Map<string, string>()
  transformAiSettingsObject(raw, (val, slotPath) => {
    if (typeof val === 'string' && val.trim()) slots.set(slotPath, val.trim())
    return val
  })
  return slots
}

/** Mask every populated API key in `raw` before crossing IPC to renderer. */
export function maskAiSettingsForIpc<T>(raw: T): T {
  return transformAiSettingsObject(raw, (val) => maskSecretForDisplay(val)).value
}

/** Mask every populated entry in a key-map record before crossing IPC to renderer. */
export function maskKeyRecordForIpc(
  keys: Record<string, string> | undefined | null,
): Record<string, string> {
  const masked: Record<string, string> = {}
  if (!keys || typeof keys !== 'object') return masked
  for (const [k, v] of Object.entries(keys)) {
    if (typeof v !== 'string') continue
    const val = maskSecretForDisplay(v)
    if (val) masked[k] = val
    else masked[k] = ''
  }
  return masked
}

/**
 * Replace any masked sentinel in `incoming` with the corresponding decrypted
 * value from `resolvedExisting` (used before running main-process AI requests).
 */
export function hydrateMaskedAiSettings<T>(incoming: T, resolvedExisting: unknown): T {
  const existingSlots = collectAiSettingsSlotValues(resolvedExisting)
  return transformAiSettingsObject(incoming, (val, slotPath) => {
    if (!isMaskedSecretValue(val)) return val
    return existingSlots.get(slotPath) ?? ''
  }).value
}

/** Replace any masked sentinel in `incomingKeys` with the value in `existingDecryptedKeys`. */
export function hydrateMaskedKeyRecord(
  incomingKeys: Record<string, unknown> | undefined | null,
  existingDecryptedKeys: Record<string, string> | undefined | null,
): Record<string, string> {
  const out: Record<string, string> = {}
  if (!incomingKeys || typeof incomingKeys !== 'object') return out
  for (const [k, rawVal] of Object.entries(incomingKeys)) {
    if (typeof rawVal !== 'string') continue
    if (isMaskedSecretValue(rawVal)) {
      const existing = existingDecryptedKeys?.[k]
      out[k] = typeof existing === 'string' ? existing : ''
    } else {
      out[k] = rawVal
    }
  }
  return out
}

function collectUnreadableEncryptedSlots(
  raw: unknown,
  cipher: SafeStorageLike | null,
): Map<string, string> {
  const unreadable = new Map<string, string>()
  transformAiSettingsObject(raw, (val, slotPath) => {
    if (isEncryptedSecret(val) && !tryDecryptSecret(val, cipher).ok) {
      unreadable.set(slotPath, val)
    }
    return val
  })
  return unreadable
}

function applyFallbackToEmptySlot(
  slotObj: unknown,
  slotPath: string,
  unreadable: ReadonlyMap<string, string>,
): void {
  const preserved = unreadable.get(slotPath)
  if (!preserved || !slotObj || typeof slotObj !== 'object' || Array.isArray(slotObj)) return
  const rec = slotObj as Record<string, unknown>
  if (typeof rec.apiKey !== 'string' || !rec.apiKey.trim()) {
    rec.apiKey = preserved
  }
}

/**
 * Encrypt plaintext keys in `incoming`, while preserving any existing
 * `enc:v1:...` key on disk that could not be decrypted unless the caller
 * explicitly provides a non-empty replacement key. Prevents unrelated setting
 * edits from wiping unreadable encrypted secrets.
 */
export function prepareAiSettingsForSave<T>(
  incoming: T,
  existingOnDisk: unknown,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): T {
  const cipher = normalizeCipher(storage)
  const existingSlots = collectAiSettingsSlotValues(existingOnDisk)
  const resolvedIncoming = transformAiSettingsObject(incoming, (val, slotPath) => {
    if (!isMaskedSecretValue(val)) return val
    return existingSlots.get(slotPath) ?? ''
  }).value
  const encrypted = encryptAiSettingsSecrets(resolvedIncoming, cipher)
  if (!encrypted || typeof encrypted !== 'object' || Array.isArray(encrypted)) {
    return encrypted
  }
  const unreadable = collectUnreadableEncryptedSlots(existingOnDisk, cipher)
  if (unreadable.size === 0) return encrypted

  const copy = { ...(encrypted as Record<string, unknown>) }
  for (const [slotPath, preserved] of unreadable) {
    if (slotPath.startsWith('providers.')) {
      const id = slotPath.slice('providers.'.length)
      const map =
        copy.providers && typeof copy.providers === 'object' && !Array.isArray(copy.providers)
          ? { ...(copy.providers as Record<string, unknown>) }
          : {}
      if (map[id] && typeof map[id] === 'object' && !Array.isArray(map[id])) {
        const entry = { ...(map[id] as Record<string, unknown>) }
        applyFallbackToEmptySlot(entry, slotPath, unreadable)
        map[id] = entry
      } else if (!(id in map)) {
        map[id] = { apiKey: preserved, model: '' }
      }
      copy.providers = map
    } else if (slotPath.startsWith('customEndpoints.') && Array.isArray(copy.customEndpoints)) {
      const targetId = slotPath.slice('customEndpoints.'.length)
      copy.customEndpoints = copy.customEndpoints.map((entry, idx) => {
        if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return entry
        const e = { ...(entry as Record<string, unknown>) }
        const id = typeof e.id === 'string' && e.id ? e.id : String(idx)
        if (id === targetId) applyFallbackToEmptySlot(e, slotPath, unreadable)
        return e
      })
    } else if (slotPath.startsWith('media.providers.')) {
      const id = slotPath.slice('media.providers.'.length)
      const media =
        copy.media && typeof copy.media === 'object' && !Array.isArray(copy.media)
          ? { ...(copy.media as Record<string, unknown>) }
          : {}
      const map =
        media.providers && typeof media.providers === 'object' && !Array.isArray(media.providers)
          ? { ...(media.providers as Record<string, unknown>) }
          : {}
      if (map[id] && typeof map[id] === 'object' && !Array.isArray(map[id])) {
        const entry = { ...(map[id] as Record<string, unknown>) }
        applyFallbackToEmptySlot(entry, slotPath, unreadable)
        map[id] = entry
      } else if (!(id in map)) {
        map[id] = { apiKey: preserved, imageModel: '', analysisModel: '' }
      }
      media.providers = map
      copy.media = media
    } else if (slotPath.startsWith('search.providers.')) {
      const id = slotPath.slice('search.providers.'.length)
      const search =
        copy.search && typeof copy.search === 'object' && !Array.isArray(copy.search)
          ? { ...(copy.search as Record<string, unknown>) }
          : {}
      const map =
        search.providers && typeof search.providers === 'object' && !Array.isArray(search.providers)
          ? { ...(search.providers as Record<string, unknown>) }
          : {}
      if (map[id] && typeof map[id] === 'object' && !Array.isArray(map[id])) {
        const entry = { ...(map[id] as Record<string, unknown>) }
        applyFallbackToEmptySlot(entry, slotPath, unreadable)
        map[id] = entry
      } else if (!(id in map)) {
        map[id] = { apiKey: preserved }
      }
      search.providers = map
      copy.search = search
    }
  }
  return copy as T
}

export function encryptKeyRecord(
  keys: Record<string, unknown> | undefined | null,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): { changed: boolean; next: Record<string, string> } {
  const cipher = normalizeCipher(storage)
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
    const enc = encryptSecret(trimmed, cipher)
    if (enc !== v) changed = true
    next[k] = enc
  }
  return { changed, next }
}

export function decryptKeyRecord(
  keys: Record<string, unknown> | undefined | null,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): Record<string, string> {
  return decryptKeyRecordWithReport(keys, storage).next
}

export function decryptKeyRecordWithReport(
  keys: Record<string, unknown> | undefined | null,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): { next: Record<string, string>; errors: SecretCipherError[]; failedKeys: string[] } {
  const cipher = normalizeCipher(storage)
  const next: Record<string, string> = {}
  const errors: SecretCipherError[] = []
  const failedKeys: string[] = []
  if (!keys || typeof keys !== 'object') return { next, errors, failedKeys }
  for (const [k, v] of Object.entries(keys)) {
    if (typeof v !== 'string') continue
    const res = tryDecryptSecret(v.trim(), cipher)
    if (!res.ok && res.error) {
      errors.push(res.error)
      failedKeys.push(k)
    }
    next[k] = res.value
  }
  return { next, errors, failedKeys }
}

/**
 * Encrypt key-map entries while preserving any existing `enc:v1:...` entry on
 * disk that could not be decrypted unless `incomingKeys[k]` provides a
 * non-empty replacement key.
 */
export function prepareKeyRecordForSave(
  incomingKeys: Record<string, unknown> | undefined | null,
  existingOnDiskKeys: unknown,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): Record<string, string> {
  const cipher = normalizeCipher(storage)
  const existingObj =
    existingOnDiskKeys &&
    typeof existingOnDiskKeys === 'object' &&
    !Array.isArray(existingOnDiskKeys)
      ? (existingOnDiskKeys as Record<string, unknown>)
      : null
  const hydratedInput: Record<string, unknown> = {}
  if (incomingKeys && typeof incomingKeys === 'object') {
    for (const [k, rawVal] of Object.entries(incomingKeys)) {
      if (typeof rawVal === 'string' && isMaskedSecretValue(rawVal)) {
        const prev = existingObj?.[k]
        hydratedInput[k] = typeof prev === 'string' ? prev.trim() : ''
      } else {
        hydratedInput[k] = rawVal
      }
    }
  }
  const next = encryptKeyRecord(hydratedInput, cipher).next
  if (
    !existingOnDiskKeys ||
    typeof existingOnDiskKeys !== 'object' ||
    Array.isArray(existingOnDiskKeys)
  ) {
    return next
  }
  for (const [k, rawVal] of Object.entries(existingOnDiskKeys as Record<string, unknown>)) {
    if (typeof rawVal !== 'string') continue
    const trimmed = rawVal.trim()
    if (!isEncryptedSecret(trimmed)) continue
    if (tryDecryptSecret(trimmed, cipher).ok) continue
    if (typeof next[k] !== 'string' || !next[k].trim()) {
      next[k] = trimmed
    }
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
    if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
      val = val.slice(1, -1)
    }
    if (val) return val
  }
  return ''
}

// Leave ambiguous duplicates untouched and preserve unrelated lines byte-for-byte.
function stripSingleGeminiKey(content: string): string | undefined {
  const entry = /^[ \t]*GEMINI_API_KEY[ \t]*=.*(?:\r?\n|$)/gm
  return content.match(entry)?.length === 1 ? content.replace(entry, '') : undefined
}

export interface MigrateSecretsOptions {
  aiSettingsPaths: readonly string[]
  appSettingsPaths?: readonly string[]
  primaryAiSettingsPath: string
  legacyConfigPath?: string
  envPaths?: readonly string[]
  storage?: SafeStorageLike | SecretCipher | null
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
  const storage = normalizeCipher(
    options.storage !== undefined ? options.storage : registeredCipher,
  )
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
        if (
          JSON.stringify(decryptedBack) !==
          JSON.stringify(decryptAiSettingsSecrets(original, storage))
        ) {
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
        existing.providers &&
        typeof existing.providers === 'object' &&
        !Array.isArray(existing.providers)
          ? { ...(existing.providers as Record<string, unknown>) }
          : {}
      const gemini =
        providers.gemini && typeof providers.gemini === 'object' && !Array.isArray(providers.gemini)
          ? { ...(providers.gemini as Record<string, unknown>) }
          : {}
      if (!verifyCanRoundTrip(cleanKey)) return false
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
      if (verified !== cleanKey) return false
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

  const userData = dirname(options.primaryAiSettingsPath)
  for (const envPath of options.envPaths ?? []) {
    if (!appEnvPath(userData, envPath)) continue
    try {
      const content = readFileSync(envPath, 'utf8')
      const key = parseSimpleEnvValue(content, 'GEMINI_API_KEY')
      const model = parseSimpleEnvValue(content, 'GEMINI_MODEL') || undefined
      const next = stripSingleGeminiKey(content)
      if (!key || next === undefined) continue
      if (persistGeminiKeyToPrimary(key, model)) {
        if (appEnvPath(userData, envPath) && readFileSync(envPath, 'utf8') === content) {
          // Replace the entry atomically. Never truncate through a link or remove the file.
          const tmp = join(userData, `.env.migration-${randomUUID()}`)
          writeFileSync(tmp, next, { flag: 'wx', mode: 0o600 })
          renameSync(tmp, envPath)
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

/**
 * Safely read JSON object from `filePath` and decrypt secrets while returning
 * any unreadable encrypted slot paths.
 */
export function readDecryptedAiSettingsFile(
  filePath: string,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): { raw: Record<string, unknown>; decrypted: Record<string, unknown>; failedSlots: string[] } {
  let raw: Record<string, unknown> = {}
  if (existsSync(filePath)) {
    try {
      const parsed: unknown = JSON.parse(readFileSync(filePath, 'utf8'))
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        raw = parsed as Record<string, unknown>
      }
    } catch {
      raw = {}
    }
  }
  const report = decryptAiSettingsSecretsWithReport(raw, storage)
  return { raw, decrypted: report.value, failedSlots: report.failedSlots }
}

/**
 * Persist sanitized AI settings to `filePath` with 0600 permissions while
 * preserving any undecryptable `enc:v1:...` secrets already on disk.
 */
export function writeProtectedAiSettingsFile<T>(
  filePath: string,
  sanitizedSettings: T,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): T {
  const { raw } = readDecryptedAiSettingsFile(filePath, storage)
  const toWrite = prepareAiSettingsForSave(sanitizedSettings, raw, storage)
  writeRestrictedJsonAtomic(filePath, toWrite)
  hardenSettingsFilePermissions(filePath)
  return toWrite
}

/**
 * Read, decrypt, normalize, and resolve `ai-settings.json` from `filePath`.
 * Shared by standalone apps so `ai:get-settings` behaves identically to shell/docs.
 */
export function getResolvedAiSettingsFromFile(
  filePath: string,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): AiSettings {
  const cipher = normalizeCipher(storage)
  const { raw, decrypted, failedSlots } = readDecryptedAiSettingsFile(filePath, cipher)
  const stored = decrypted as Partial<AiSettings> & LegacyAiSettings
  if (
    (stored.provider ?? 'genspark') === 'genspark' &&
    stored.gskToolsEnabled === false &&
    failedSlots.length === 0
  ) {
    stored.gskToolsEnabled = true
    writeRestrictedJsonAtomic(
      filePath,
      prepareAiSettingsForSave({ ...raw, gskToolsEnabled: true }, raw, cipher),
    )
    hardenSettingsFilePermissions(filePath)
  }
  const settings = resolveAiSettings(stored, defaultAiSettings())
  settings.provider = activeProvider(settings)
  return settings
}

/**
 * Schema-validate `rawInput` and persist encrypted AI settings to `filePath`,
 * preserving any undecryptable `enc:v1:...` entries already stored on disk.
 */
export function saveSanitizedAiSettingsToFile(
  filePath: string,
  rawInput: unknown,
  storage: SafeStorageLike | SecretCipher | null = registeredCipher,
): { ok: true; settings: AiSettings } | { ok: false } {
  const sanitized = sanitizeAiSettings(rawInput)
  if (!sanitized) return { ok: false }
  const { decrypted } = readDecryptedAiSettingsFile(filePath, storage)
  const hydrated = hydrateMaskedAiSettings(sanitized, decrypted)
  const geminiKey = hydrated.providers?.gemini?.apiKey?.trim()
  if (geminiKey && !isMaskedSecretValue(geminiKey)) {
    process.env.GEMINI_API_KEY = geminiKey
  }
  if (hydrated.providers?.gemini?.model?.trim()) {
    process.env.GEMINI_MODEL = hydrated.providers.gemini.model.trim()
  }
  writeProtectedAiSettingsFile(filePath, hydrated, storage)
  return { ok: true, settings: hydrated }
}

export function defaultUserConfigRoots(
  homeDir: string,
  platform = process.platform,
): {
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
  const appDirs = [
    'DTOffice',
    'DT Office',
    'GenOffice',
    'AI Office',
    'DTOffice-Dev',
    'GenOffice-Dev',
    'GenOffice Dev',
    'DT Office-Dev',
  ]
  return {
    appDataBase,
    aiSettingsPaths: appDirs.map((d) => join(appDataBase, d, 'ai-settings.json')),
    appSettingsPaths: appDirs.map((d) => join(appDataBase, d, 'app-settings.json')),
    primaryAiSettingsPath: join(appDataBase, 'DTOffice', 'ai-settings.json'),
    legacyConfigPath: join(homeDir, '.pdf2word_config.json'),
  }
}
