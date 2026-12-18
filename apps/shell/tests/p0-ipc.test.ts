import { join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { describe, expect, it, vi } from 'vitest'
import { trustedIpcEvent } from '../../../fixtures/trusted-ipc-event'
import { allowsRendererIpc, guardedIpcMain } from '../../../packages/electron-utils/src/guarded-ipc'
import { devRendererUrl } from '../../../packages/electron-utils/src/renderer-scheme'
import { requiresHomeWindow } from '../src/main/home-ipc-policy'
import { HOME_CHANNELS as channels } from '../src/shared/home-api'

const root = resolve('renderer')
const home = pathToFileURL(join(root, 'index.html')).href
const tab = 'genoffice-app://docs/index.html?mode=tab'
const policy = {
  isPackaged: () => true,
  homeRendererRoot: root,
  homeOnly: requiresHomeWindow,
  homeId: () => 7,
}
const event = (url = home, id = 7) => trustedIpcEvent({ id }, url)

describe('Home file and log IPC', () => {
  it.each([
    channels.recents,
    channels.searchFiles,
    channels.statPaths,
    channels.duplicateFile,
    channels.renameFile,
    channels.deleteFiles,
    channels.movePaths,
    channels.listFolder,
    channels.createFolder,
    channels.renameFolder,
    channels.deleteFolder,
    channels.dropFolderRoots,
    channels.clearMcpLogs,
    channels.getMcpLogs,
    channels.openMcpLogFile,
  ])('requires the live Home frame for %s', (channel) => {
    expect(allowsRendererIpc(event(), channel, policy)).toBe(true)
    expect(allowsRendererIpc(event(home, 8), channel, policy)).toBe(false)
    expect(allowsRendererIpc(event(tab), channel, policy)).toBe(false)
    expect(allowsRendererIpc(event(), channel, { ...policy, homeId: () => undefined })).toBe(false)
    expect(
      allowsRendererIpc(event(pathToFileURL(join(root, 'update.html')).href), channel, policy),
    ).toBe(false)
  })
  it('keeps shared actions available to local editors and help', () => {
    expect(allowsRendererIpc(event(tab, 8), channels.openPath, policy)).toBe(true)
    expect(
      allowsRendererIpc(
        event('genoffice-app://help/index.html?mode=help', 8),
        channels.getLanguage,
        policy,
      ),
    ).toBe(true)
  })
  it('rejects missing, stale, blank or nested frames before dispatch', () => {
    const current = event()
    for (const invalid of [
      {},
      { sender: { id: 7 } },
      { ...current, senderFrame: null },
      { ...current, sender: { ...current.sender, mainFrame: null } },
      { ...current, sender: { ...current.sender, getURL: () => tab } },
      { ...current, senderFrame: { ...current.senderFrame, url: '' } },
      { ...current, senderFrame: { ...current.senderFrame, frameTreeNodeId: 9 } },
    ])
      expect(allowsRendererIpc(invalid, channels.deleteFiles, policy)).toBe(false)
  })
  it.each([
    'https://example.org',
    'http://localhost:5199/',
    'file:///outside/index.html',
    'genoffice-app://unknown/index.html',
    'genoffice-app://docs/other.html',
    'genoffice-app://docs:5555/index.html',
    'html-preview://doc/1',
  ])('rejects %s for shared IPC in production', (url) => {
    expect(allowsRendererIpc(event(url), channels.openPath, policy)).toBe(false)
  })
  it('blocks both invoke and one-way messages without calling their handlers', () => {
    const callbacks = new Map<string, (e: unknown, ...args: unknown[]) => unknown>()
    const register = (name: string, fn: (e: unknown, ...args: unknown[]) => unknown) =>
      callbacks.set(name, fn)
    const local = guardedIpcMain({ handle: register, on: register } as never, policy)
    const listener = vi.fn()
    local.handle(channels.getMcpLogs, listener)
    local.on('drop', listener)
    expect(() => callbacks.get(channels.getMcpLogs)!(event(tab))).toThrow('Untrusted IPC sender')
    callbacks.get('drop')!({})
    expect(listener).not.toHaveBeenCalled()
    callbacks.get('drop')!(event(tab), 'report.docx')
    expect(listener).toHaveBeenCalledOnce()
  })
})
describe('development renderer overrides', () => {
  it.each(['http://localhost:5173', 'http://127.0.0.1:5199', 'http://[::1]:5174'])(
    'accepts %s only in development',
    (url) => {
      expect(devRendererUrl(false, url + '/')).toBe(url)
      expect(devRendererUrl(true, url)).toBeUndefined()
    },
  )
  it.each([
    'https://example.org',
    'http://localhost.example.org',
    'file:///foo',
    'http://user@localhost',
    'http://localhost:5173/other',
    'invalid',
  ])('rejects %s', (url) => {
    expect(devRendererUrl(false, url)).toBeUndefined()
    expect(devRendererUrl(true, url)).toBeUndefined()
  })
})
