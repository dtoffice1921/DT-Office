import { randomBytes } from 'node:crypto'
import { chmod, mkdir, readFile, rename, unlink, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import {
  encryptSecret,
  getRegisteredSecretCipher,
  hardenSettingsFilePermissions,
  isEncryptedSecret,
  isMaskedSecretValue,
  maskSecretForDisplay,
  tryDecryptSecret,
  type SafeStorageLike,
  type SecretCipher,
} from '@dtoffice/ai-provider'
import type { ImageHostConfig } from '../shared/ipc'
import { normalizeImageHostConfig } from './image-host'

function isCipherAvailable(storage: SafeStorageLike | SecretCipher | null): boolean {
  if (!storage) return false
  return 'isEncryptionAvailable' in storage
    ? storage.isEncryptionAvailable()
    : storage.isAvailable()
}

function encryptImageHostSecrets(
  config: ImageHostConfig | null,
  storage: SafeStorageLike | SecretCipher | null = getRegisteredSecretCipher(),
): ImageHostConfig | null {
  if (!config) return null
  const next: ImageHostConfig = { ...config }
  if (typeof next.secretAccessKey === 'string' && next.secretAccessKey) {
    next.secretAccessKey = encryptSecret(next.secretAccessKey, storage)
  }
  if (typeof next.token === 'string' && next.token) {
    next.token = encryptSecret(next.token, storage)
  }
  return next
}

function decryptImageHostSecrets(
  rawConfig: unknown,
  storage: SafeStorageLike | SecretCipher | null = getRegisteredSecretCipher(),
): { config: ImageHostConfig | null; needsMigration: boolean } {
  if (!rawConfig || typeof rawConfig !== 'object' || Array.isArray(rawConfig)) {
    return { config: null, needsMigration: false }
  }

  const candidate: Record<string, unknown> = { ...(rawConfig as Record<string, unknown>) }
  const canEncrypt = isCipherAvailable(storage)
  let needsMigration = false

  if (typeof candidate.secretAccessKey === 'string' && candidate.secretAccessKey.trim()) {
    const rawSecret = candidate.secretAccessKey.trim()
    if (!isEncryptedSecret(rawSecret) && canEncrypt) needsMigration = true
    const res = tryDecryptSecret(rawSecret, storage)
    if (!res.ok || !res.value) return { config: null, needsMigration: false }
    candidate.secretAccessKey = res.value
  }

  if (typeof candidate.token === 'string' && candidate.token.trim()) {
    const rawTok = candidate.token.trim()
    if (!isEncryptedSecret(rawTok) && canEncrypt) needsMigration = true
    const res = tryDecryptSecret(rawTok, storage)
    if (!res.ok || !res.value) return { config: null, needsMigration: false }
    candidate.token = res.value
  }

  const normalized = normalizeImageHostConfig(candidate)
  return { config: normalized, needsMigration: normalized ? needsMigration : false }
}

/** Return an IPC-safe copy of `config` with secret credentials masked. */
export function maskImageHostForIpc(config: ImageHostConfig | null): ImageHostConfig | null {
  if (!config) return null
  return {
    ...config,
    ...(typeof config.secretAccessKey === 'string' && config.secretAccessKey
      ? { secretAccessKey: maskSecretForDisplay(config.secretAccessKey) }
      : {}),
    ...(typeof config.token === 'string' && config.token
      ? { token: maskSecretForDisplay(config.token) }
      : {}),
  }
}

export async function readMarkdownSettingsFile(filePath: string): Promise<Record<string, unknown>> {
  try {
    const raw = JSON.parse(await readFile(filePath, 'utf8'))
    return raw && typeof raw === 'object' && !Array.isArray(raw)
      ? (raw as Record<string, unknown>)
      : {}
  } catch {
    return {}
  }
}

export async function writeMarkdownSettingsFile(
  filePath: string,
  data: Record<string, unknown>,
): Promise<void> {
  await mkdir(dirname(filePath), { recursive: true })
  const tmpPath = join(
    dirname(filePath),
    `.markdown-settings.${process.pid}.${randomBytes(6).toString('hex')}.tmp`,
  )
  const body = JSON.stringify(data, null, 2) + '\n'
  try {
    await writeFile(tmpPath, body, { encoding: 'utf8', mode: 0o600 })
    if (process.platform !== 'win32') {
      await chmod(tmpPath, 0o600)
    }
    await rename(tmpPath, filePath)
  } catch (err) {
    await unlink(tmpPath).catch(() => {})
    throw err
  }
  hardenSettingsFilePermissions(filePath)
}

/**
 * Read decrypted `imageHost` config from `filePath`, lazily migrating any legacy
 * plaintext credentials to `enc:v1:` and `0o600` file mode when cipher is available.
 */
export async function readImageHostConfigFromFile(
  filePath: string,
  storage: SafeStorageLike | SecretCipher | null = getRegisteredSecretCipher(),
): Promise<ImageHostConfig | null> {
  const rawFile = await readMarkdownSettingsFile(filePath)
  const { config, needsMigration } = decryptImageHostSecrets(rawFile.imageHost ?? null, storage)
  if (!config) return null
  if (needsMigration) {
    try {
      await writeMarkdownSettingsFile(filePath, {
        ...rawFile,
        imageHost: encryptImageHostSecrets(config, storage),
      })
    } catch {
      // Best-effort lazy migration; keep decrypted config available.
    }
  }
  return config
}

/**
 * Hydrate masked secret fields against existing decrypted config on disk, normalize,
 * encrypt secrets, and persist atomically with 0o600 permissions.
 */
export async function saveImageHostConfigToFile(
  filePath: string,
  incoming: unknown,
  storage: SafeStorageLike | SecretCipher | null = getRegisteredSecretCipher(),
): Promise<{ ok: boolean; saved: ImageHostConfig | null }> {
  const rawFile = await readMarkdownSettingsFile(filePath)
  if (incoming === null) {
    await writeMarkdownSettingsFile(filePath, { ...rawFile, imageHost: null })
    return { ok: true, saved: null }
  }
  if (!incoming || typeof incoming !== 'object' || Array.isArray(incoming)) {
    return { ok: false, saved: null }
  }
  const existing = decryptImageHostSecrets(rawFile.imageHost ?? null, storage).config
  const candidate: Record<string, unknown> = { ...(incoming as Record<string, unknown>) }
  if (existing && candidate.kind === existing.kind) {
    if (isMaskedSecretValue(candidate.secretAccessKey)) {
      candidate.secretAccessKey = existing.secretAccessKey ?? ''
    }
    if (isMaskedSecretValue(candidate.token)) {
      candidate.token = existing.token ?? ''
    }
  } else {
    if (isMaskedSecretValue(candidate.secretAccessKey)) candidate.secretAccessKey = ''
    if (isMaskedSecretValue(candidate.token)) candidate.token = ''
  }

  const normalized = normalizeImageHostConfig(candidate)
  if (normalized === null) return { ok: false, saved: null }

  await writeMarkdownSettingsFile(filePath, {
    ...rawFile,
    imageHost: encryptImageHostSecrets(normalized, storage),
  })
  return { ok: true, saved: normalized }
}
