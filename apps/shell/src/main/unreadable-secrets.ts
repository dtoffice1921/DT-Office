import { existsSync, readFileSync } from 'node:fs'
import {
  decryptAiSettingsSecretsWithReport,
  decryptKeyRecordWithReport,
  type SafeStorageLike,
  type SecretCipher,
} from '@dtoffice/ai-provider'
import { readAppSettings } from './app-settings'

export interface UnreadableSecretsReport {
  aiSlots: string[]
  fileSearchKeys: string[]
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value)
}

/** Report AI slots and fileSearch keys/jevKeys whose encrypted secrets cannot be decrypted. */
export function collectUnreadableSecrets(
  aiSettingsPath: string,
  appSettingsPath: string,
  storage?: SafeStorageLike | SecretCipher | null,
): UnreadableSecretsReport {
  let aiSlots: string[] = []
  if (existsSync(aiSettingsPath)) {
    try {
      aiSlots = decryptAiSettingsSecretsWithReport(
        JSON.parse(readFileSync(aiSettingsPath, 'utf8')),
        storage,
      ).failedSlots
    } catch {
      aiSlots = []
    }
  }
  const rawFs = readAppSettings(appSettingsPath).fileSearch
  if (!isRecord(rawFs)) return { aiSlots, fileSearchKeys: [] }

  const failed = new Set<string>()
  for (const record of [rawFs.keys, rawFs.jevKeys]) {
    if (!isRecord(record)) continue
    for (const key of decryptKeyRecordWithReport(record, storage).failedKeys) {
      failed.add(key)
    }
  }
  return { aiSlots, fileSearchKeys: [...failed] }
}
