import { join } from 'node:path'
import { disableGsk } from '@dtoffice/ai-search'
import { dtofficeUserDataDir } from './gui'

/**
 * The cloud commands (search / image / media) reuse the editors' provider
 * routing: Genspark when signed in (~/.genoffice/auth.json) and cloud tools
 * are on, otherwise the BYOK provider chosen in the app's AI settings. That
 * settings file lives in the shell's Electron userData directory, which dtoffice
 * has to locate without Electron.
 */
export function aiSettingsPath(env: NodeJS.ProcessEnv): string {
  return (
    (env.DTOFFICE_AI_SETTINGS ?? env.GENOFFICE_AI_SETTINGS) ||
    join(dtofficeUserDataDir(env), 'ai-settings.json')
  )
}

/** First http(s) proxy in the usual environment variables, as the app's main process reads them. */
export function proxyUrlFromEnv(env: NodeJS.ProcessEnv): string | null {
  return (
    [
      env.HTTPS_PROXY,
      env.https_proxy,
      env.HTTP_PROXY,
      env.http_proxy,
      env.ALL_PROXY,
      env.all_proxy,
    ].find((v) => v && /^https?:\/\//.test(v)) ?? null
  )
}

let prepared = false

/** Once per process: proxy for fetch and the gsk children, and the packaged gsk CLI location. */
export async function prepareCloud(env: NodeJS.ProcessEnv): Promise<void> {
  if (prepared) return
  prepared = true
  disableGsk()
  const proxy = proxyUrlFromEnv(env)
  if (proxy) {
    const { ProxyAgent, setGlobalDispatcher } = await import('undici')
    setGlobalDispatcher(new ProxyAgent(proxy))
  }
}
