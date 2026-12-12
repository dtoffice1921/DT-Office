// The AI features of the Lite build (phase 5): the desktop app's unified AI
// handlers (docs-main registerAiIpc: settings, chat, streaming, search,
// images), project chats, skills and file naming, answered in the sidecar for
// every window, so Word, Excel, PowerPoint, PDF, Markdown and HTML reach the
// same providers as in the desktop app.
//
// One difference from the desktop app: Lite has no Genspark sign-in, so the
// "Gemini" choice that goes through Genspark's server (provider `genspark`)
// is not offered. Every other provider (Gemini with a Google API key, Claude,
// OpenAI, DeepSeek, ...) works as before.

import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'

import { configuredDefaultSaveDir } from '@genoffice/electron-utils'
import { getUiLang } from '@genoffice/i18n'
import {
  AI_PROVIDERS,
  isProviderUsable,
  type AiProviderId,
  type AiSettings,
} from '@genoffice/ai-provider'

import { createCliRunner, type CliRunner } from '../../shell/src/main/mcp/cli-runner'

import { app, ipcMain } from './electron'

type Handler = (event: never, ...args: unknown[]) => unknown

/** Swap the handler of `channel` for one that can call the original. */
function wrap(channel: string, make: (original: Handler) => Handler): void {
  const original = ipcMain.handlers.get(channel) as Handler | undefined
  if (!original) return
  ipcMain.removeHandler(channel)
  ipcMain.handle(channel, make(original) as never)
}

const GENSPARK: AiProviderId = 'genspark'

/**
 * The first provider other than Genspark that has its key (or endpoint), else
 * Gemini, which then asks for one. CLI providers (Codex) count as usable
 * without any setup, so they are not picked for the user.
 */
function liteProvider(settings: AiSettings): AiProviderId {
  if (settings.provider !== GENSPARK && isProviderUsable(settings, settings.provider)) {
    return settings.provider
  }
  for (const meta of AI_PROVIDERS) {
    if (meta.id === GENSPARK || meta.id === settings.provider || meta.needsCliPath) continue
    if (isProviderUsable(settings, meta.id)) return meta.id
  }
  return 'gemini'
}

/** The provider saved in the settings file, before the desktop handler's checks. */
function savedProvider(): string | undefined {
  try {
    const file = join(app.getPath('userData'), 'ai-settings.json')
    return (JSON.parse(readFileSync(file, 'utf-8')) as { provider?: string }).provider
  } catch {
    return undefined
  }
}

function withoutGenspark<T>(settings: T): T {
  if (!settings || typeof settings !== 'object') return settings
  const s = settings as unknown as AiSettings
  if (s.provider !== GENSPARK) return settings
  return { ...s, provider: liteProvider(s) } as unknown as T
}

/**
 * First start: take the AI settings (provider, API keys, models) the desktop
 * DT Office app saved on this computer, so they need not be typed again.
 */
function adoptDesktopSettings(): void {
  const mine = join(app.getPath('userData'), 'ai-settings.json')
  if (existsSync(mine)) return
  const desktop = join(app.getPath('appData'), 'DT Office', 'ai-settings.json')
  if (!existsSync(desktop)) return
  try {
    JSON.parse(readFileSync(desktop, 'utf-8'))
    mkdirSync(dirname(mine), { recursive: true })
    copyFileSync(desktop, mine)
  } catch (error) {
    console.error('[sidecar] could not read the desktop AI settings:', error)
  }
}

/** Lite's own rules on top of the desktop handlers. */
function liteOverrides(): void {
  // no Genspark account in Lite: the model pickers then hide its "Gemini" choice
  wrap('ai:gsk-status', () => () => ({ loggedIn: false }))
  wrap('ai:gsk-login', () => () => {
    throw new Error('Genspark sign-in is not part of DT Office Lite')
  })
  // the desktop handler turns a saved Genspark choice without its sign-in
  // into Gemini, which has no key here: pick a provider that works instead
  wrap('ai:get-settings', (original) => async (event, ...args) => {
    const settings = (await original(event, ...args)) as AiSettings
    if (savedProvider() !== GENSPARK || !settings || typeof settings !== 'object') {
      return withoutGenspark(settings)
    }
    return { ...settings, provider: liteProvider({ ...settings, provider: GENSPARK }) }
  })
  wrap(
    'ai:set-settings',
    (original) =>
      (event, settings, ...rest) =>
        original(event, withoutGenspark(settings), ...rest),
  )
  for (const channel of ['ai:stream', 'ai:chat']) {
    wrap(channel, (original) => (event, request, ...rest) => {
      if (request && typeof request === 'object' && 'settings' in request) {
        const r = request as { settings: unknown }
        return original(event, { ...r, settings: withoutGenspark(r.settings) }, ...rest)
      }
      return original(event, request, ...rest)
    })
  }
}

/** The knowledge base (starred files) is a Home feature Lite does not have. */
function knowledgeBaseStubs(): void {
  const stub = (channel: string, value: unknown) => {
    if (!ipcMain.handlers.has(channel)) ipcMain.handle(channel, () => value)
  }
  stub('kb:list', [])
  stub('kb:search', [])
  stub('kb:read', null)
}

export interface AiDeps {
  /** file of the document a window shows, for the skills' allowed folders */
  senderFile: (webContentsId: number) => string | undefined
}

export async function startAi(deps: AiDeps): Promise<void> {
  adoptDesktopSettings()
  const docs = await import('../../docs/src/main/docs-main')
  docs.registerAiIpc()
  docs.registerProjectIpc()
  const naming = await import('../../shell/src/main/ai-naming-service')
  naming.registerAiNamingIpc(() => getUiLang())
  const skills = await import('../../shell/src/main/user-cli')
  let runner: CliRunner | undefined
  skills.registerUserSkillsIpc({
    cliRunner: () =>
      (runner ??= createCliRunner({
        executable: process.execPath,
        entry: join(
          (process as { resourcesPath?: string }).resourcesPath ?? '',
          'cli',
          'genoffice.cjs',
        ),
      })),
    folderRoots: () => [configuredDefaultSaveDir(app as never)],
    senderFile: deps.senderFile,
  })
  knowledgeBaseStubs()
  liteOverrides()
}
