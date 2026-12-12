// The AI model settings of the Lite build (phase 5): the desktop app's own
// settings pane (SettingsModal's AiModelPane) in a window of its own, opened
// by the AI panels' "model settings" button. Its window.aiOffice calls reach
// the same handlers as in the desktop app, answered by the Node sidecar.
import { createRoot } from 'react-dom/client'
import { createI18n, htmlDir, htmlLang, normalizeLang, type Lang } from '@genoffice/i18n'
import { AI_PROVIDERS, type AiSettings } from '@genoffice/ai-provider/browser'
import { getProviderAdapter } from '@genoffice/ai-provider/browser'
import '@genoffice/ui/tokens.css'
import '@genoffice/ui/dropdown.css'
import { ipcRenderer } from '../compat/electron-shim'
import { AiModelPane } from '../../../shell/src/renderer/src/SettingsModal'
import { strings } from '../../../shell/src/renderer/src/strings'
import type { StringKey } from '../../../shell/src/renderer/src/locale'
import type { HomeApi } from '../../../shell/src/shared/home-api'
import './ai-settings.css'

declare global {
  interface Window {
    aiOffice: HomeApi
  }
}

/** Lite has no Genspark sign-in, so its "Gemini" choice (provider genspark) is not offered. */
const LITE_PROVIDERS = AI_PROVIDERS.filter((meta) => meta.id !== 'genspark')

const aiOffice: Partial<HomeApi> = {
  onAiSettingsChanged(handler) {
    const listener = () => handler()
    ipcRenderer.on('ai:settings-changed', listener)
    return () => ipcRenderer.removeListener('ai:settings-changed', listener)
  },
  async getAiSettings() {
    return (await ipcRenderer.invoke('ai:get-settings')) as AiSettings
  },
  async setAiSettings(settings) {
    await ipcRenderer.invoke('ai:set-settings', settings)
  },
  getAiProviders() {
    return LITE_PROVIDERS.map((meta) => {
      let defaultBaseUrl = ''
      if (!meta.needsBaseUrl && !meta.needsCliPath) {
        defaultBaseUrl = getProviderAdapter(meta.id).resolveEndpoint({
          apiKey: '',
          model: meta.defaultModel,
        }).baseUrl
      }
      return { ...meta, defaultBaseUrl }
    }) as ReturnType<HomeApi['getAiProviders']>
  },
  async getCodexModels(cliPath) {
    return (await ipcRenderer.invoke('ai:codex-models', cliPath)) as Awaited<
      ReturnType<HomeApi['getCodexModels']>
    >
  },
  async getCustomModels(baseUrl, apiKey, api) {
    return (await ipcRenderer.invoke('ai:custom-models', {
      baseUrl,
      apiKey,
      ...(api ? { api } : {}),
    })) as Awaited<ReturnType<HomeApi['getCustomModels']>>
  },
  async testAiSettings(settings) {
    const result: unknown = await ipcRenderer.invoke('ai:chat', {
      settings,
      system: 'You are a connectivity test. Reply with the single word OK.',
      user: 'ping',
    })
    const raw = (result ?? {}) as { ok?: unknown; error?: unknown }
    return raw.ok === true
      ? { ok: true }
      : { ok: false, error: typeof raw.error === 'string' ? raw.error : 'Connection failed' }
  },
}
window.aiOffice = aiOffice as HomeApi

const translate = createI18n(strings)

async function start(): Promise<void> {
  const [language, theme] = await Promise.all([
    ipcRenderer.invoke('app:get-language').catch(() => 'vi'),
    ipcRenderer.invoke('app:get-theme').catch(() => 'system'),
  ])
  const lang: Lang = normalizeLang(typeof language === 'string' ? language : 'vi')
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)
  if (theme === 'dark' || theme === 'light') document.documentElement.dataset.theme = theme
  const t = (key: StringKey, params?: Record<string, string | number>) =>
    translate(lang, key, params)
  document.title = t('setSecAiModel')
  const root = document.getElementById('root')
  if (root) createRoot(root).render(<AiModelPane t={t} />)
}

void start()
