/**
 * html2docx BrowserDriver over a hidden BrowserWindow. The converter drives
 * the page through webContents.executeJavaScript and the Chrome DevTools
 * Protocol (device metrics, network idle, screenshots), so the export sees
 * the document exactly as the preview does: scripts on, assets through
 * html-asset://, no preload and no Node.
 */
import { realpathSync } from 'node:fs'
import { BlockList, isIP } from 'node:net'
import { dirname, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { BrowserWindow } from 'electron'
import type { Debugger, Session, WebContents } from 'electron'
import type { BrowserDriver, ScreenshotOptions, Viewport } from '../driver'

const NETWORK_QUIET_MS = 500
const POLL_MS = 100

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

const BLOCKED_NETS = (() => {
  const list = new BlockList()
  list.addSubnet('0.0.0.0', 8)
  list.addSubnet('10.0.0.0', 8)
  list.addSubnet('100.64.0.0', 10)
  list.addSubnet('127.0.0.0', 8)
  list.addSubnet('169.254.0.0', 16)
  list.addSubnet('172.16.0.0', 12)
  list.addSubnet('192.0.0.0', 24)
  list.addSubnet('192.168.0.0', 16)
  list.addSubnet('198.18.0.0', 15)
  list.addSubnet('224.0.0.0', 4)
  list.addSubnet('240.0.0.0', 4)
  list.addAddress('::', 'ipv6')
  list.addAddress('::1', 'ipv6')
  list.addSubnet('::', 96, 'ipv6')
  list.addSubnet('64:ff9b::', 96, 'ipv6')
  list.addSubnet('fc00::', 7, 'ipv6')
  list.addSubnet('fe80::', 10, 'ipv6')
  list.addSubnet('ff00::', 8, 'ipv6')
  return list
})()

interface DriverNetworkPolicy {
  allowedDir?: string
  blockRemoteNetwork: boolean
}

const driverPolicies = new WeakMap<Session, Map<number, DriverNetworkPolicy>>()

function safeRealpath(path: string): string {
  try {
    return realpathSync(path)
  } catch {
    return resolve(path)
  }
}

function isLocalOrPrivateHost(hostname: string): boolean {
  const clean = hostname
    .replace(/^\[|\]$/g, '')
    .toLowerCase()
    .replace(/\.+$/, '')
  if (!clean || clean === 'localhost') return true
  if (clean.endsWith('.localhost') || clean.endsWith('.local') || clean.endsWith('.internal')) {
    return true
  }
  const family = isIP(clean)
  if (family === 4) return BLOCKED_NETS.check(clean, 'ipv4')
  if (family === 6) return BLOCKED_NETS.check(clean, 'ipv6')
  return false
}

export function isAllowedDriverRequest(rawUrl: string, policy: DriverNetworkPolicy): boolean {
  let url: URL
  try {
    url = new URL(rawUrl)
  } catch {
    return false
  }
  if (url.protocol === 'about:' || url.protocol === 'data:' || url.protocol === 'blob:' || url.protocol === 'html-asset:') {
    return true
  }
  if (url.protocol === 'file:') {
    if (!policy.allowedDir) return false
    try {
      const target = safeRealpath(fileURLToPath(url))
      const root = safeRealpath(policy.allowedDir)
      const prefix = root.endsWith(sep) ? root : `${root}${sep}`
      return target === root || target.startsWith(prefix)
    } catch {
      return false
    }
  }
  if (url.protocol === 'http:' || url.protocol === 'https:') {
    if (policy.blockRemoteNetwork) return false
    return !isLocalOrPrivateHost(url.hostname)
  }
  return false
}

export interface ElectronDriverOptions {
  /** Block all http(s) requests in addition to loopback/private SSRF targets. */
  blockRemoteNetwork?: boolean
}

export class ElectronBrowserDriver implements BrowserDriver {
  private readonly inflight = new Set<string>()
  private readonly policy: DriverNetworkPolicy

  private constructor(
    private readonly win: BrowserWindow,
    private readonly wc: WebContents,
    private readonly cdp: Debugger,
    options: ElectronDriverOptions,
  ) {
    this.policy = { blockRemoteNetwork: options.blockRemoteNetwork === true }
    let map = driverPolicies.get(wc.session)
    if (!map) {
      map = new Map()
      driverPolicies.set(wc.session, map)
      const mapRef = map
      wc.session.webRequest.onBeforeRequest((details, callback) => {
        const entry =
          details.webContentsId !== undefined ? mapRef.get(details.webContentsId) : undefined
        if (!entry) {
          callback({})
          return
        }
        callback({ cancel: !isAllowedDriverRequest(details.url, entry) })
      })
    }
    map.set(wc.id, this.policy)
    wc.once('destroyed', () => {
      driverPolicies.get(wc.session)?.delete(wc.id)
    })
  }

  static async create(
    viewport: Viewport,
    options: ElectronDriverOptions = {},
  ): Promise<ElectronBrowserDriver> {
    const win = new BrowserWindow({
      show: false,
      width: viewport.width,
      height: viewport.height,
      webPreferences: {
        sandbox: true,
        contextIsolation: true,
        nodeIntegration: false,
        backgroundThrottling: false,
      },
    })
    try {
      const wc = win.webContents
      wc.setWindowOpenHandler(() => ({ action: 'deny' }))
      // nobody can answer a beforeunload prompt in a hidden window
      wc.on('will-prevent-unload', (event) => event.preventDefault())
      // a fresh window has no renderer yet and CDP commands would wait for one
      await wc.loadURL('about:blank')
      const cdp = wc.debugger
      cdp.attach('1.3')
      const driver = new ElectronBrowserDriver(win, wc, cdp, options)
      wc.on('will-navigate', (event, navUrl) => {
        if (!isAllowedDriverRequest(navUrl, driver.policy)) event.preventDefault()
      })
      cdp.on('message', (_event, method, params) => driver.onCdpMessage(method, params))
      await cdp.sendCommand('Page.enable')
      await cdp.sendCommand('Network.enable')
      await driver.setViewport(viewport)
      return driver
    } catch (err) {
      if (!win.isDestroyed()) win.destroy()
      throw err
    }
  }

  private onCdpMessage(method: string, params: any): void {
    if (method === 'Network.requestWillBeSent') this.inflight.add(params.requestId)
    else if (method === 'Network.loadingFinished' || method === 'Network.loadingFailed') {
      this.inflight.delete(params.requestId)
    } else if (method === 'Page.javascriptDialogOpening') {
      // alert/confirm/prompt would block the renderer forever; dismiss like Playwright does
      void this.cdp.sendCommand('Page.handleJavaScriptDialog', { accept: false }).catch(() => {})
    }
  }

  async setViewport(viewport: Viewport): Promise<void> {
    this.win.setContentSize(viewport.width, viewport.height)
    await this.cdp.sendCommand('Emulation.setDeviceMetricsOverride', {
      width: viewport.width,
      height: viewport.height,
      deviceScaleFactor: viewport.deviceScaleFactor,
      mobile: false,
    })
  }

  async goto(url: string, { timeoutMs }: { timeoutMs: number }): Promise<void> {
    if (url.startsWith('file:')) {
      try {
        this.policy.allowedDir = dirname(fileURLToPath(url))
      } catch {
        this.policy.allowedDir = undefined
      }
    }
    const deadline = Date.now() + timeoutMs
    this.inflight.clear()
    // loadURL settles on load or failure; a stalled subresource can hold it past
    // the deadline, so stop the load and convert what has rendered (CLI behavior)
    let timer: NodeJS.Timeout | undefined
    const timedOut = new Promise<'timeout'>((resolve) => {
      timer = setTimeout(() => resolve('timeout'), timeoutMs)
    })
    // a main-frame load error (or the ERR_ABORTED our stop() causes after a
    // timeout) means: convert whatever rendered, like the CLI does
    const load = this.wc.loadURL(url).then(
      () => 'loaded' as const,
      () => 'failed' as const,
    )
    try {
      const result = await Promise.race([load, timedOut])
      if (result === 'timeout' && !this.wc.isDestroyed()) this.wc.stop()
    } finally {
      clearTimeout(timer)
    }
    // networkidle: no request in flight for NETWORK_QUIET_MS; give up at the deadline
    let quietSince: number | null = null
    while (Date.now() < deadline) {
      if (this.inflight.size === 0) {
        quietSince ??= Date.now()
        if (Date.now() - quietSince >= NETWORK_QUIET_MS) return
      } else {
        quietSince = null
      }
      await sleep(POLL_MS)
    }
  }

  evaluate<T>(fn: string | ((arg?: any) => T | Promise<T>), arg?: unknown): Promise<T> {
    const expression =
      typeof fn === 'string'
        ? fn
        : `(${fn.toString()})(${arg === undefined ? '' : JSON.stringify(arg)})`
    return this.wc.executeJavaScript(expression, true) as Promise<T>
  }

  async addScript(source: string): Promise<void> {
    await this.wc.executeJavaScript(source, true)
  }

  async addInitScript(source: string): Promise<void> {
    await this.cdp.sendCommand('Page.addScriptToEvaluateOnNewDocument', { source })
  }

  async screenshot(options: ScreenshotOptions): Promise<Uint8Array> {
    if (options.omitBackground) {
      await this.cdp.sendCommand('Emulation.setDefaultBackgroundColorOverride', {
        color: { r: 0, g: 0, b: 0, a: 0 },
      })
    }
    try {
      const { data } = (await this.cdp.sendCommand('Page.captureScreenshot', {
        format: 'png',
        captureBeyondViewport: true,
        ...(options.clip ? { clip: { ...options.clip, scale: 1 } } : {}),
      })) as { data: string }
      return Buffer.from(data, 'base64')
    } finally {
      if (options.omitBackground) {
        await this.cdp.sendCommand('Emulation.setDefaultBackgroundColorOverride', {})
      }
    }
  }

  async screenshotElement(
    selector: string,
    options: Pick<ScreenshotOptions, 'omitBackground'>,
  ): Promise<Uint8Array | null> {
    const box = await this.evaluate<{ x: number; y: number; width: number; height: number } | null>(
      (sel: string) => {
        const node = document.querySelector(sel)
        if (!node) return null
        const r = node.getBoundingClientRect()
        return {
          x: Math.max(0, Math.round(r.left + window.scrollX)),
          y: Math.max(0, Math.round(r.top + window.scrollY)),
          width: Math.round(r.width),
          height: Math.round(r.height),
        }
      },
      selector,
    )
    if (!box || box.width <= 0 || box.height <= 0) return null
    return this.screenshot({ clip: box, omitBackground: options.omitBackground })
  }

  elementExists(selector: string): Promise<boolean> {
    return this.evaluate<boolean>((sel: string) => document.querySelector(sel) !== null, selector)
  }

  /** Whether the hidden window is already gone (destroyed externally or by a crash). */
  isWindowDestroyed(): boolean {
    return this.win.isDestroyed()
  }

  /** Forcibly tear the hidden window down; for watchdogs that must stop a
   *  conversion whose renderer never yields (a pending executeJavaScript can
   *  never settle, so a graceful close would never run either). */
  destroyNow(): void {
    driverPolicies.get(this.wc.session)?.delete(this.wc.id)
    if (!this.win.isDestroyed()) this.win.destroy()
  }

  async close(): Promise<void> {
    driverPolicies.get(this.wc.session)?.delete(this.wc.id)
    try {
      this.cdp.detach()
    } catch {
      // already detached with the page
    }
    if (!this.win.isDestroyed()) this.win.destroy()
  }
}
