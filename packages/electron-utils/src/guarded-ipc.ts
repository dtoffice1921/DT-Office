import type { IpcMain } from 'electron'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { isTrustedIpcSender, type IpcEventLike } from './ipc-sender-guard'
import { devRendererUrl, RENDERER_SCHEME } from './renderer-scheme'

interface IpcPolicy {
  isPackaged: () => boolean
  /** The Home document also invokes shared editor APIs (AI, projects, attachments). */
  homeRendererRoot?: string
  homeOnly?: (channel: string) => boolean
  homeId?: () => number | undefined
}

export function allowsRendererIpc(
  event: IpcEventLike,
  channel: string,
  policy: IpcPolicy,
): boolean {
  try {
    const dev = policy.isPackaged() === false
    const homeOnly = policy.homeOnly?.(channel)
    const id = homeOnly ? policy.homeId?.() : undefined
    if (homeOnly && id === undefined) return false
    const url = new URL(event.senderFrame?.url ?? '')
    if (url.username || url.password) return false
    if (url.protocol === `${RENDERER_SCHEME}:` && (url.port || url.pathname !== '/index.html'))
      return false
    const root = policy.homeRendererRoot
    if (url.protocol === 'file:') {
      if (!root || url.href !== pathToFileURL(join(root, 'index.html')).href) return false
    } else if (homeOnly) {
      const home = devRendererUrl(!dev, process.env.ELECTRON_RENDERER_URL)
      if (!home || url.origin !== new URL(home).origin || url.pathname !== '/') return false
    }
    return isTrustedIpcSender(event, {
      isDev: dev,
      allowedFileRoots: root ? [root] : [],
      ...(id !== undefined ? { requiredWebContentsId: id } : {}),
    })
  } catch {
    // The frame or its WebContents may have disappeared during navigation.
    return false
  }
}

/** Local registration facade. Never patches Electron's process-wide singleton. */
export function guardedIpcMain(raw: IpcMain, policy: IpcPolicy) {
  const handle: IpcMain['handle'] = (channel, listener) =>
    raw.handle(channel, (event, ...args) => {
      if (!allowsRendererIpc(event, channel, policy)) throw new Error('Untrusted IPC sender')
      return listener(event, ...args)
    })
  const on: IpcMain['on'] = (channel, listener) =>
    raw.on(channel, (event, ...args) => {
      if (allowsRendererIpc(event, channel, policy)) listener(event, ...args)
    })
  return {
    handle,
    on,
    removeHandler: (channel: string) => raw.removeHandler?.(channel),
    removeAllListeners: (channel: string) => raw.removeAllListeners?.(channel),
  }
}
