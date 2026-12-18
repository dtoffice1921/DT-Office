export type {
  AiCustomCompat,
  AiCustomEndpoint,
  AiCustomModelProfile,
  AiCustomProfile,
  AiCustomProtocol,
  AiChatRequest,
  AiChatResponse,
  AiMediaProviderConfig,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiMediaSettings,
  AiAnalysisProtocol,
  AiImageProtocol,
  AiSearchProviderId,
  AiSearchProviderMeta,
  AiSearchSettings,
  CodexModelCatalog,
  AiProviderConfig,
  AiProviderId,
  AiProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  AiTokenUsage,
  GenSparkAccountStatus,
  LegacyAiSettings,
} from './types'
export {
  AI_PROVIDERS,
  DEFAULT_MAX_OUTPUT_TOKENS,
  GENSPARK_LLM_BASE_URLS,
  MAX_MAX_OUTPUT_TOKENS,
  MIN_MAX_OUTPUT_TOKENS,
  activeProvider,
  clampMaxOutputTokens,
  cloudToolsEnabled,
  defaultAiSettings,
  isProviderUsable,
  maxOutputTokensOf,
  resolveAiSettings,
} from './providers'
export {
  activeCustomEndpoint,
  customEndpointLabel,
  newCustomEndpointId,
  removeCustomEndpoint,
  resolveCustomEndpoints,
  selectCustomEndpoint,
  upsertCustomEndpoint,
} from './custom-endpoints'
export {
  AI_CUSTOM_PROTOCOLS,
  declaredModelProfile,
  normalizeCustomProfile,
  resolveCustomProfile,
} from './custom-profile'
export type { ResolvedCustomProfile } from './custom-profile'
export { resolveProfileCredential } from './credential-env'
export type { EnvLookup } from './credential-env'
export {
  AI_MEDIA_PROVIDERS,
  GEMINI_MEDIA_BASE_URL,
  OPENAI_IMAGES_BASE_URL,
  activeMediaConfig,
  activeMediaProvider,
  defaultAiMediaSettings,
  getMediaProviderMeta,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
  mediaConfigUsable,
  providerHasCapability,
  resolveAiMediaSettings,
  videoAnalysisAvailable,
} from './media'
export type { MediaCapability } from './media'
export {
  AI_SEARCH_PROVIDERS,
  activeSearchProvider,
  defaultAiSearchSettings,
  resolveAiSearchSettings,
} from './search-settings'
export {
  analyzeMediaWithProvider,
  generateImageWithProvider,
  sniffImageMime,
  testMediaProvider,
} from './media-protocols'
export type {
  AnalyzeMediaInput,
  ByokMediaProviderId,
  GenerateImageInput,
  MediaBlob,
} from './media-protocols'
export {
  AI_PROVIDER_ADAPTERS,
  getProviderAdapter,
  modelLacksVision,
  normalizeBaseUrl,
} from './registry'
export type {
  AiProtocol,
  ProviderAdapter,
  ProviderCapabilities,
  ResolvedEndpoint,
} from './registry'
export { sanitizeAiSettings, sanitizeCliPath, validCliPath } from './ai-settings-guard'
export {
  isThinkingEffort,
  resolveThinkingEffort,
  thinkingShapeFor,
  THINKING_LEVELS,
  type ThinkingEffort,
  type ThinkingShape,
} from './thinking-effort'
export { chatForProvider } from './chat'
export { aiFetch, setAiUserAgent, setRescueFetch } from './fetch'
export { isAiNetworkError } from './network-error'
export { isAiOverloadedError } from './overload-error'
export { isAiRegionBlockedError } from './region-error'
export { parseOutputCapRejection } from './output-cap'
export { AiCreditsError, sseLines, streamForProvider } from './stream'
export type { StreamCallbacks } from './stream'
export {
  AI_CHAT_RESPONSE_TIMEOUT_MS,
  AI_CONNECT_TIMEOUT_MS,
  AI_IDLE_TIMEOUT_MS,
  AiTimeoutError,
  createStreamWatchdog,
} from './watchdog'
export type { StreamWatchdog } from './watchdog'
export {
  CLI_ENCRYPTED_KEY_HINT,
  ENCRYPTED_SECRET_PREFIX,
  MASKED_SECRET_SENTINEL,
  SecretCipherError,
  decryptAiSettingsSecrets,
  decryptAiSettingsSecretsWithReport,
  decryptKeyRecord,
  decryptKeyRecordWithReport,
  decryptSecret,
  defaultUserConfigRoots,
  encryptAiSettingsSecrets,
  encryptKeyRecord,
  encryptSecret,
  getRegisteredSecretCipher,
  getResolvedAiSettingsFromFile,
  hardenSettingsFilePermissions,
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
  writeProtectedAiSettingsFile,
  type DecryptSecretResult,
  type MigrateSecretsOptions,
  type MigrateSecretsSummary,
  type SafeStorageLike,
  type SecretCipher,
  type SecretDecryptErrorCode,
} from './secret-store'
export { appEnvPath } from './app-env'
export * from './geminiService'
