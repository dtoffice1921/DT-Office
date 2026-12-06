import { GoogleGenerativeAI } from '@google/generative-ai'
import { registerFallbackGeminiKeyResolver } from './providers'
import {
  CLI_ENCRYPTED_KEY_HINT,
  SecretCipherError,
  defaultUserConfigRoots,
  getRegisteredSecretCipher,
  migrateLegacyPlaintextSecrets,
  tryDecryptSecret,
} from './secret-store'

// Helper to parse key-value lines from a .env file without external dependencies
function parseEnvContent(content: string): void {
  for (const line of content.split(/\r?\n/)) {
    const trimmed = line.trim()
    if (!trimmed || trimmed.startsWith('#')) continue
    const eqIdx = trimmed.indexOf('=')
    if (eqIdx !== -1) {
      const key = trimmed.slice(0, eqIdx).trim()
      let val = trimmed.slice(eqIdx + 1).trim()
      if (
        (val.startsWith('"') && val.endsWith('"')) ||
        (val.startsWith("'") && val.endsWith("'"))
      ) {
        val = val.slice(1, -1)
      }
      if (!process.env[key] && val) {
        process.env[key] = val
      }
    }
  }
}

let envLoaded = false
let cachedEnvApiKey = ''
let lastEncryptedSecretError: SecretCipherError | null = null

export function resetGeminiEnvCache(): void {
  envLoaded = false
  cachedEnvApiKey = ''
  lastEncryptedSecretError = null
}

export function getLastEncryptedSecretError(): SecretCipherError | null {
  return lastEncryptedSecretError
}

function buildMissingGeminiKeyError(): Error {
  if (lastEncryptedSecretError) {
    return new SecretCipherError(
      lastEncryptedSecretError.code,
      `${CLI_ENCRYPTED_KEY_HINT} (${lastEncryptedSecretError.code})`,
      { cause: lastEncryptedSecretError },
    )
  }
  return new Error('Vui lòng cấu hình GEMINI_API_KEY trong tệp .env')
}

// Load .env from common locations (cached after first execution unless forced)
export function loadEnv(force = false): void {
  if (envLoaded && !force) {
    return
  }
  envLoaded = true
  if (typeof process === 'undefined' || !process.versions?.node) {
    return
  }
  try {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const fs = require('fs')
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const path = require('path')
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const os = require('os')

    const home = os.homedir()
    const cwd = typeof process.cwd === 'function' ? process.cwd() : ''
    const roots = defaultUserConfigRoots(home)
    const appDataBase = roots.appDataBase

    const cipher = getRegisteredSecretCipher()
    if (cipher?.isEncryptionAvailable() && !process.env.VITEST) {
      migrateLegacyPlaintextSecrets({
        aiSettingsPaths: roots.aiSettingsPaths,
        appSettingsPaths: roots.appSettingsPaths,
        primaryAiSettingsPath: roots.primaryAiSettingsPath,
        legacyConfigPath: roots.legacyConfigPath,
        envPaths: [
          path.join(appDataBase, 'DTOffice', '.env'),
          path.join(appDataBase, 'DTOffice', '.env'),
          path.join(appDataBase, 'GenOffice-Dev', '.env'),
        ],
      })
    }

    // 1. Prioritize DTOffice Settings (ai-settings.json, decrypting cipher-sealed values)
    for (const p of roots.aiSettingsPaths) {
      if (fs.existsSync(p)) {
        try {
          const raw = JSON.parse(fs.readFileSync(p, 'utf8'))
          const decrypted = tryDecryptSecret(raw?.providers?.gemini?.apiKey)
          if (!decrypted.ok && decrypted.error && !lastEncryptedSecretError) {
            lastEncryptedSecretError = decrypted.error
          }
          const k = decrypted.value
          if (k && typeof k === 'string' && k.trim()) {
            lastEncryptedSecretError = null
            process.env.GEMINI_API_KEY = k.trim()
            if (raw?.providers?.gemini?.model) {
              process.env.GEMINI_MODEL = raw.providers.gemini.model
            }
            break
          }
        } catch {}
      }
    }

    // 2. Fallback to .env files (parsed natively, zero dependency on dotenv)
    const possiblePaths = [
      path.resolve(cwd, '.env'),
      path.join(home, 'DTOffice', 'DToffice-main', '.env'),
      path.join(home, 'DTOffice', '.env'),
      path.join(home, '.env'),
      path.join(appDataBase, 'DTOffice', '.env'),
      path.join(appDataBase, 'DTOffice', '.env'),
      path.join(appDataBase, 'GenOffice-Dev', '.env'),
      path.resolve(cwd, '..', '.env'),
    ]
    if (typeof __dirname !== 'undefined') {
      possiblePaths.push(
        path.join(__dirname, '..', '..', '..', '.env'),
        path.join(__dirname, '..', '..', '.env'),
        path.join(__dirname, '..', '.env'),
      )
    }
    if (!process.env.GEMINI_API_KEY) {
      for (const p of possiblePaths) {
        if (fs.existsSync(p)) {
          try {
            const txt = fs.readFileSync(p, 'utf8')
            parseEnvContent(txt)
            if (process.env.GEMINI_API_KEY) break
          } catch {}
        }
      }
    }

    // 3. Fallback to legacy ~/.pdf2word_config.json if still unset
    if (!process.env.GEMINI_API_KEY) {
      const legacyCfg = path.join(home, '.pdf2word_config.json')
      if (fs.existsSync(legacyCfg)) {
        try {
          const raw = JSON.parse(fs.readFileSync(legacyCfg, 'utf8'))
          if (raw?.api_key && typeof raw.api_key === 'string' && raw.api_key.trim()) {
            process.env.GEMINI_API_KEY = raw.api_key.trim()
          }
        } catch {}
      }
    }

    if (process.env.GEMINI_API_KEY) {
      cachedEnvApiKey = process.env.GEMINI_API_KEY.trim()
    }
  } catch {}
}

export const DEFAULT_GEMINI_MODEL = 'gemini-3.5-flash-lite'

const GEMINI_SERVICE_FALLBACK_CHAIN = [
  'gemini-3.5-flash-lite',
  'gemini-3.5-flash',
  'gemini-3.6-flash',
] as const

function nextServiceFallbackModel(currentModel: string): string | null {
  const idx = GEMINI_SERVICE_FALLBACK_CHAIN.indexOf(
    currentModel as (typeof GEMINI_SERVICE_FALLBACK_CHAIN)[number],
  )
  if (idx === -1) return GEMINI_SERVICE_FALLBACK_CHAIN[0]
  return idx + 1 < GEMINI_SERVICE_FALLBACK_CHAIN.length
    ? (GEMINI_SERVICE_FALLBACK_CHAIN[idx + 1] ?? null)
    : null
}

export function getGeminiApiKey(explicitKey?: string): string {
  if (explicitKey !== undefined) {
    return explicitKey.trim()
  }
  const envKey = (process.env.GEMINI_API_KEY || '').trim()
  if (envKey) {
    cachedEnvApiKey = envKey
    return envKey
  }
  if (!envLoaded) {
    loadEnv()
    return (process.env.GEMINI_API_KEY || cachedEnvApiKey || '').trim()
  }
  return cachedEnvApiKey
}

export function getGeminiClient(explicitKey?: string): GoogleGenerativeAI {
  const key = getGeminiApiKey(explicitKey)
  if (!key) {
    throw buildMissingGeminiKeyError()
  }
  return new GoogleGenerativeAI(key)
}

export interface GeminiStreamOptions {
  prompt: string
  context?: string
  systemInstruction?: string
  modelName?: string
  apiKey?: string
  signal?: AbortSignal
  onChunk: (chunk: string) => void
  onError?: (err: Error) => void
  onComplete?: () => void
}

export interface GeminiContentOptions {
  prompt: string
  context?: string
  systemInstruction?: string
  modelName?: string
  apiKey?: string
}

/** Format error message for Gemini API errors */
export function formatGeminiError(err: unknown): Error {
  if (err instanceof Error) {
    const msg = err.message
    if (
      msg.includes('429') ||
      msg.toLowerCase().includes('resource has been exhausted') ||
      msg.toLowerCase().includes('quota')
    ) {
      return new Error(
        'Quá giới hạn số lượng yêu cầu (Rate Limit 429) từ Gemini API. Vui lòng thử lại sau giây lát.',
      )
    }
    if (
      msg.includes('503') ||
      msg.toLowerCase().includes('high demand') ||
      msg.toLowerCase().includes('unavailable')
    ) {
      return new Error(
        'Mô hình Gemini hiện đang quá tải tạm thời (503 Service Unavailable). Vui lòng thử lại sau giây lát.',
      )
    }
    if (
      msg.includes('401') ||
      msg.includes('403') ||
      msg.toLowerCase().includes('api key not valid') ||
      msg.toLowerCase().includes('unauthorized')
    ) {
      return new Error(
        'Khóa API không hợp lệ hoặc không có quyền truy cập (Unauthorized 401/403). Vui lòng kiểm tra lại GEMINI_API_KEY trong tệp .env.',
      )
    }
    return err
  }
  return new Error(String(err))
}

/**
 * Sinh nội dung dạng luồng (Streaming Completion) sử dụng Google Gemini SDK.
 * Hỗ trợ nhận prompt, ngữ cảnh văn bản (context) và chỉ dẫn hệ thống (system instructions).
 */
export async function generateStreamingContent(options: GeminiStreamOptions): Promise<void> {
  const {
    prompt,
    context,
    systemInstruction,
    modelName = process.env.GEMINI_MODEL || DEFAULT_GEMINI_MODEL,
    apiKey,
    signal,
    onChunk,
    onError,
    onComplete,
  } = options

  let hasEmittedChunk = false
  try {
    const key = getGeminiApiKey(apiKey)
    if (!key) {
      const err = buildMissingGeminiKeyError()
      onError?.(err)
      throw err
    }

    const genAI = getGeminiClient(key)
    const model = genAI.getGenerativeModel({
      model: modelName,
      ...(systemInstruction ? { systemInstruction } : {}),
    })

    // Ghép ngữ cảnh văn bản được bôi đen / context nếu có
    let fullPrompt = prompt
    if (context && context.trim()) {
      fullPrompt = `[Ngữ cảnh / Đoạn văn bản liên quan]:\n"""\n${context.trim()}\n"""\n\n[Yêu cầu]:\n${prompt}`
    }

    if (signal?.aborted) {
      throw new Error('Yêu cầu đã bị hủy')
    }

    const result = await model.generateContentStream(fullPrompt, signal ? { signal } : undefined)

    for await (const chunk of result.stream) {
      if (signal?.aborted) {
        throw new Error('Yêu cầu đã bị hủy')
      }
      const text = chunk.text()
      if (text) {
        hasEmittedChunk = true
        onChunk(text)
      }
    }

    onComplete?.()
  } catch (rawError) {
    const rawMsg = String(rawError)
    const isRetryable =
      !hasEmittedChunk &&
      !signal?.aborted &&
      (rawMsg.includes('503') ||
        rawMsg.includes('404') ||
        rawMsg.includes('429') ||
        rawMsg.includes('quota') ||
        rawMsg.includes('RESOURCE_EXHAUSTED') ||
        rawMsg.includes('overloaded') ||
        rawMsg.includes('no longer available') ||
        rawMsg.includes('not found') ||
        rawMsg.includes('Service Unavailable'))
    const nextModel = isRetryable ? nextServiceFallbackModel(modelName) : null
    if (nextModel) {
      return generateStreamingContent({ ...options, modelName: nextModel })
    }
    const err = formatGeminiError(rawError)
    onError?.(err)
    throw err
  }
}

/**
 * Sinh nội dung một lần (Non-streaming Completion).
 */
export async function generateContent(options: GeminiContentOptions): Promise<string> {
  const {
    prompt,
    context,
    systemInstruction,
    modelName = process.env.GEMINI_MODEL || DEFAULT_GEMINI_MODEL,
    apiKey,
  } = options

  try {
    const key = getGeminiApiKey(apiKey)
    if (!key) {
      throw buildMissingGeminiKeyError()
    }

    const genAI = getGeminiClient(key)
    const model = genAI.getGenerativeModel({
      model: modelName,
      ...(systemInstruction ? { systemInstruction } : {}),
    })

    let fullPrompt = prompt
    if (context && context.trim()) {
      fullPrompt = `[Ngữ cảnh / Đoạn văn bản liên quan]:\n"""\n${context.trim()}\n"""\n\n[Yêu cầu]:\n${prompt}`
    }

    const result = await model.generateContent(fullPrompt)
    return result.response.text()
  } catch (rawError) {
    const rawMsg = String(rawError)
    const isRetryable =
      rawMsg.includes('503') ||
      rawMsg.includes('404') ||
      rawMsg.includes('429') ||
      rawMsg.includes('quota') ||
      rawMsg.includes('RESOURCE_EXHAUSTED') ||
      rawMsg.includes('overloaded') ||
      rawMsg.includes('no longer available') ||
      rawMsg.includes('not found') ||
      rawMsg.includes('Service Unavailable')
    const nextModel = isRetryable ? nextServiceFallbackModel(modelName) : null
    if (nextModel) {
      return generateContent({ ...options, modelName: nextModel })
    }
    throw formatGeminiError(rawError)
  }
}

registerFallbackGeminiKeyResolver(getGeminiApiKey)
