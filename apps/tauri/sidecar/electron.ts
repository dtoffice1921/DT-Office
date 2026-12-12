// `electron` for the Node sidecar: the main-process API the Sheets, Slides and
// PDF modules call, answered in Node where it can be (paths, IPC routing) and
// forwarded to the Tauri shell where only it can (dialogs, opening files,
// window titles). Anything not listed is a lenient stub: calling it logs once
// (DTO_DEBUG) and returns undefined instead of crashing a module at import.
import { EventEmitter } from 'node:events'
import { homedir, tmpdir } from 'node:os'
import { join } from 'node:path'

import { call, post, encodeValue } from './host'

const debug = !!process.env.DTO_DEBUG
const reported = new Set<string>()
function stubbed(name: string): void {
  if (debug && !reported.has(name)) {
    reported.add(name)
    console.error(`[sidecar] electron stub: ${name}`)
  }
}

/**
 * A harmless stand-in for any member nobody implemented: callable (returns
 * undefined) and with members of its own, so `a.b.c()` chains do not throw.
 */
function stub(name: string): unknown {
  return new Proxy(function () {}, {
    get(_fn, prop) {
      if (prop === 'then' || typeof prop === 'symbol') return undefined
      return stub(`${name}.${String(prop)}`)
    },
    apply() {
      stubbed(name)
      return undefined
    },
    construct() {
      stubbed(`new ${name}`)
      return stub(`${name}()`) as object
    },
  })
}

/** Wrap an object so unknown members are harmless stubs. */
function lenient<T extends object>(name: string, target: T): T {
  return new Proxy(target, {
    get(obj, prop, receiver) {
      if (prop in obj || typeof prop === 'symbol') return Reflect.get(obj, prop, receiver)
      if (prop === 'then') return undefined
      return stub(`${name}.${String(prop)}`)
    },
  })
}

// ---------------------------------------------------------------- app

export interface ShellPaths {
  home?: string
  appData?: string
  userData?: string
  temp?: string
  documents?: string
  downloads?: string
  desktop?: string
  resources?: string
  /** the live MCP server's socket (sidecar/live-mcp.ts) */
  liveSocket?: string
}

const runtime = {
  paths: {} as ShellPaths,
  version: '0.0.0',
  locale: 'vi',
}

export function configureHost(init: {
  paths?: ShellPaths
  version?: string
  locale?: string
}): void {
  runtime.paths = init.paths ?? {}
  if (init.version) runtime.version = init.version
  if (init.locale) runtime.locale = init.locale
}

class App extends EventEmitter {
  name = 'DT Office Lite'
  isPackaged = true
  commandLine = lenient('app.commandLine', {
    appendSwitch(): void {},
    hasSwitch: (): boolean => false,
    getSwitchValue: (): string => '',
  })
  private readonly overrides = new Map<string, string>()

  getPath(name: string): string {
    const set = this.overrides.get(name)
    if (set) return set
    const p = runtime.paths
    const home = p.home ?? homedir()
    switch (name) {
      case 'home':
        return home
      case 'appData':
        return p.appData ?? join(home, '.config')
      case 'userData':
        return p.userData ?? join(p.appData ?? join(home, '.config'), 'DT Office Lite')
      case 'sessionData':
        return this.getPath('userData')
      case 'temp':
        return p.temp ?? tmpdir()
      case 'documents':
        return p.documents ?? join(home, 'Documents')
      case 'downloads':
        return p.downloads ?? join(home, 'Downloads')
      case 'desktop':
        return p.desktop ?? join(home, 'Desktop')
      case 'logs':
        return join(this.getPath('userData'), 'logs')
      case 'exe':
        return process.execPath
      default:
        return join(this.getPath('userData'), name)
    }
  }
  setPath(name: string, value: string): void {
    this.overrides.set(name, value)
  }
  getName(): string {
    return this.name
  }
  getVersion(): string {
    return runtime.version
  }
  getLocale(): string {
    return runtime.locale
  }
  getSystemLocale(): string {
    return runtime.locale
  }
  getPreferredSystemLanguages(): string[] {
    return [runtime.locale]
  }
  getAppPath(): string {
    return runtime.paths.resources ?? __dirname
  }
  isReady(): boolean {
    return true
  }
  whenReady(): Promise<void> {
    return Promise.resolve()
  }
  requestSingleInstanceLock(): boolean {
    return true
  }
  quit(): void {
    stubbed('app.quit')
  }
  exit(): void {
    stubbed('app.exit')
  }
  addRecentDocument(): void {}
  clearRecentDocuments(): void {}
  setAccessibilitySupportEnabled(): void {}
  getGPUFeatureStatus(): Record<string, string> {
    return {}
  }
  getAppMetrics(): unknown[] {
    return []
  }
  focus(): void {}
}

export const app = lenient('app', new App())

// ---------------------------------------------------------------- windows

let nextWebContentsId = 1
const byId = new Map<number, FakeWebContents>()
const byLabel = new Map<string, FakeWebContents>()
let focusedLabel: string | null = null
/** label the next WebContents binds to (set while an app creates its view) */
let bindingLabel: string | null = null

export function bindNextWebContents(label: string): void {
  bindingLabel = label
}

export function webContentsForLabel(label: string): FakeWebContents | undefined {
  return byLabel.get(label)
}

export function setFocusedLabel(label: string): void {
  focusedLabel = label
}

class FakeWebContents extends EventEmitter {
  readonly id = nextWebContentsId++
  label: string
  private destroyed = false
  private url = ''
  owner: FakeBrowserWindow | null = null
  readonly session = lenient('webContents.session', {})
  readonly mainFrame = { url: '' }

  constructor() {
    super()
    this.setMaxListeners(0)
    this.label = bindingLabel ?? `hidden-${this.id}`
    bindingLabel = null
    byId.set(this.id, this)
    if (!this.label.startsWith('hidden-')) byLabel.set(this.label, this)
  }

  send(channel: string, ...args: unknown[]): void {
    if (this.destroyed || this.label.startsWith('hidden-')) return
    post({ t: 'emit', win: this.label, channel, args: encodeValue(args) as unknown[] })
  }
  isDestroyed(): boolean {
    return this.destroyed
  }
  /** the window closed (sidecar 'close' message) */
  destroy(): void {
    if (this.destroyed) return
    this.destroyed = true
    byId.delete(this.id)
    if (byLabel.get(this.label) === this) byLabel.delete(this.label)
    this.emit('destroyed')
    this.owner?.emitClosed()
  }
  loadURL(url: string): Promise<void> {
    this.url = url
    this.mainFrame.url = url
    return Promise.resolve()
  }
  loadFile(): Promise<void> {
    return Promise.resolve()
  }
  getURL(): string {
    return this.url
  }
  reload(): void {
    void call('window.reload', { win: this.label })
  }
  focus(): void {
    void call('window.focus', { win: this.label })
  }
  isFocused(): boolean {
    return focusedLabel === this.label
  }
  setWindowOpenHandler(): void {}
  getOwnerBrowserWindow(): FakeBrowserWindow | null {
    return this.owner
  }
  getType(): string {
    return 'window'
  }
  async getPrintersAsync(): Promise<unknown[]> {
    return []
  }
  print(_options?: unknown, callback?: (ok: boolean, reason: string) => void): void {
    void call('window.print', { win: this.label }).then(
      () => callback?.(true, ''),
      (error: Error) => callback?.(false, error.message),
    )
  }
  async printToPDF(options: Record<string, unknown> = {}): Promise<Buffer> {
    const bytes = await call<Buffer>('window.printToPDF', { win: this.label, options })
    return Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes as Uint8Array)
  }
  async executeJavaScript(): Promise<unknown> {
    stubbed('webContents.executeJavaScript')
    return undefined
  }
  async capturePage(): Promise<NativeImage> {
    stubbed('webContents.capturePage')
    return new NativeImage(Buffer.alloc(0))
  }
  setZoomFactor(): void {}
  getZoomFactor(): number {
    return 1
  }
  undo(): void {}
  redo(): void {}
  copy(): void {}
  paste(): void {}
  cut(): void {}
  selectAll(): void {}
  openDevTools(): void {}
  isDevToolsOpened(): boolean {
    return false
  }
  setBackgroundThrottling(): void {}
  setAudioMuted(): void {}
  invalidate(): void {}
  isLoading(): boolean {
    return false
  }
  close(): void {
    void call('window.close', { win: this.label })
  }
}

export type { FakeWebContents }

export const webContents = {
  fromId(id: number): FakeWebContents | undefined {
    return byId.get(id)
  },
  getAllWebContents(): FakeWebContents[] {
    return [...byId.values()]
  },
  getFocusedWebContents(): FakeWebContents | null {
    return (focusedLabel && byLabel.get(focusedLabel)) || null
  },
}

let nextWindowId = 1
const windows = new Map<string, FakeBrowserWindow>()

class FakeBrowserWindow extends EventEmitter {
  readonly id = nextWindowId++
  readonly webContents: FakeWebContents
  private title = ''
  private closed = false
  private readonly hidden: boolean

  constructor(options: Record<string, unknown> = {}) {
    super()
    this.setMaxListeners(0)
    this.webContents = new FakeWebContents()
    this.webContents.owner = this
    this.hidden = this.webContents.label.startsWith('hidden-')
    if (!this.hidden) windows.set(this.webContents.label, this)
    // a BrowserWindow an app opens for itself (export, print) has no Tauri
    // window behind it; it never loads anything
    if (this.hidden && options.show !== false) stubbed('new BrowserWindow (shown)')
  }

  static fromWebContents(wc: FakeWebContents | null | undefined): FakeBrowserWindow | null {
    if (!wc) return null
    return wc.owner ?? windows.get(wc.label) ?? null
  }
  static getAllWindows(): FakeBrowserWindow[] {
    return [...windows.values()]
  }
  static getFocusedWindow(): FakeBrowserWindow | null {
    return (focusedLabel && windows.get(focusedLabel)) || null
  }
  static fromId(id: number): FakeBrowserWindow | null {
    return [...windows.values()].find((w) => w.id === id) ?? null
  }

  get label(): string {
    return this.webContents.label
  }
  emitClosed(): void {
    if (this.closed) return
    this.closed = true
    windows.delete(this.label)
    this.emit('closed')
  }
  isDestroyed(): boolean {
    return this.closed
  }
  destroy(): void {
    if (this.hidden) {
      this.webContents.destroy()
      return
    }
    this.close()
  }
  close(): void {
    if (!this.hidden) void call('window.close', { win: this.label })
  }
  setTitle(title: string): void {
    this.title = title
    if (!this.hidden) void call('window.setTitle', { win: this.label, title })
  }
  getTitle(): string {
    return this.title
  }
  setDocumentEdited(edited: boolean): void {
    if (!this.hidden) void call('window.setEdited', { win: this.label, edited })
  }
  setRepresentedFilename(path: string): void {
    if (!this.hidden) void call('window.setPath', { win: this.label, path })
  }
  loadURL(url: string): Promise<void> {
    return this.webContents.loadURL(url)
  }
  loadFile(): Promise<void> {
    return Promise.resolve()
  }
  focus(): void {
    this.webContents.focus()
  }
  isFocused(): boolean {
    return this.webContents.isFocused()
  }
  show(): void {}
  hide(): void {}
  isVisible(): boolean {
    return !this.hidden
  }
  isMinimized(): boolean {
    return false
  }
  restore(): void {}
  isFullScreen(): boolean {
    return false
  }
  setFullScreen(): void {}
  getBounds(): { x: number; y: number; width: number; height: number } {
    return { x: 0, y: 0, width: 1200, height: 800 }
  }
  getContentBounds(): { x: number; y: number; width: number; height: number } {
    return this.getBounds()
  }
  setBounds(): void {}
  getContentView(): { addChildView(): void; removeChildView(): void; children: unknown[] } {
    return { addChildView() {}, removeChildView() {}, children: [] }
  }
  setMenu(): void {}
  setMenuBarVisibility(): void {}
  setVibrancy(): void {}
  setBackgroundColor(): void {}
  setSheetOffset(): void {}
}

export const BrowserWindow = new Proxy(FakeBrowserWindow, {
  construct(target, args) {
    return lenient('BrowserWindow', Reflect.construct(target, args) as FakeBrowserWindow)
  },
})
export type BrowserWindow = FakeBrowserWindow

class FakeWebContentsView extends EventEmitter {
  readonly webContents = new FakeWebContents()
  setBounds(): void {}
  getBounds(): { x: number; y: number; width: number; height: number } {
    return { x: 0, y: 0, width: 1200, height: 800 }
  }
  setBackgroundColor(): void {}
  setVisible(): void {}
  setBorderRadius(): void {}
}
export const WebContentsView = new Proxy(FakeWebContentsView, {
  construct(target, args) {
    return lenient('WebContentsView', Reflect.construct(target, args) as FakeWebContentsView)
  },
})
export const BaseWindow = BrowserWindow
export const BrowserView = WebContentsView

function windowLabel(win: unknown): string | null {
  if (win instanceof FakeBrowserWindow) return win.label
  return focusedLabel
}

// ---------------------------------------------------------------- ipcMain

export interface InvokeEvent {
  sender: FakeWebContents
  senderFrame: { url: string }
  frameId: number
  processId: number
  returnValue?: unknown
  reply(channel: string, ...args: unknown[]): void
}

type Handler = (event: InvokeEvent, ...args: unknown[]) => unknown

class IpcMain extends EventEmitter {
  readonly handlers = new Map<string, Handler>()

  constructor() {
    super()
    this.setMaxListeners(0)
  }
  handle(channel: string, handler: Handler): void {
    if (this.handlers.has(channel)) {
      throw new Error(`Attempted to register a second handler for '${channel}'`)
    }
    this.handlers.set(channel, handler)
    announce(channel)
  }
  handleOnce(channel: string, handler: Handler): void {
    this.handle(channel, (event, ...args) => {
      this.handlers.delete(channel)
      return handler(event, ...args)
    })
  }
  removeHandler(channel: string): void {
    this.handlers.delete(channel)
  }
  override on(channel: string | symbol, listener: (...args: unknown[]) => void): this {
    if (typeof channel === 'string') announce(channel)
    return super.on(channel, listener)
  }
  override once(channel: string | symbol, listener: (...args: unknown[]) => void): this {
    if (typeof channel === 'string') announce(channel)
    return super.once(channel, listener)
  }
}

export const ipcMain = new IpcMain()

let announceTimer: NodeJS.Timeout | null = null
const announced = new Set<string>()
const toAnnounce = new Set<string>()
function announce(channel: string): void {
  if (announced.has(channel)) return
  announced.add(channel)
  toAnnounce.add(channel)
  if (announceTimer) return
  announceTimer = setTimeout(() => {
    announceTimer = null
    post({ t: 'channels', channels: [...toAnnounce] })
    toAnnounce.clear()
  }, 0)
}

export function announcedChannels(): string[] {
  return [...announced]
}

export function makeEvent(sender: FakeWebContents): InvokeEvent {
  return {
    sender,
    senderFrame: { url: sender.getURL() },
    frameId: 1,
    processId: 1,
    reply: (channel, ...args) => sender.send(channel, ...args),
  }
}

// ---------------------------------------------------------------- dialog

interface MessageBoxOptions {
  type?: string
  title?: string
  message?: string
  detail?: string
  buttons?: string[]
  defaultId?: number
  cancelId?: number
  checkboxLabel?: string
}

function splitParent<T>(a: unknown, b: unknown): [string | null, T] {
  if (b === undefined) return [focusedLabel, a as T]
  return [windowLabel(a), b as T]
}

export const dialog = lenient('dialog', {
  async showMessageBox(
    a: unknown,
    b?: unknown,
  ): Promise<{ response: number; checkboxChecked: boolean }> {
    const [win, options] = splitParent<MessageBoxOptions>(a, b)
    const response = await call<number>('dialog.message', { win, ...options })
    return {
      response: typeof response === 'number' ? response : (options.cancelId ?? 0),
      checkboxChecked: false,
    }
  },
  showMessageBoxSync(a: unknown, b?: unknown): number {
    const [, options] = splitParent<MessageBoxOptions>(a, b)
    stubbed('dialog.showMessageBoxSync')
    return options.cancelId ?? 0
  },
  async showErrorBox(title: string, content: string): Promise<void> {
    await call('dialog.message', {
      win: focusedLabel,
      type: 'error',
      title,
      message: title,
      detail: content,
    })
  },
  async showOpenDialog(
    a: unknown,
    b?: unknown,
  ): Promise<{ canceled: boolean; filePaths: string[] }> {
    const [win, options] = splitParent<Record<string, unknown>>(a, b)
    const filePaths = (await call<string[] | null>('dialog.open', { win, ...options })) ?? []
    return { canceled: filePaths.length === 0, filePaths }
  },
  async showSaveDialog(a: unknown, b?: unknown): Promise<{ canceled: boolean; filePath: string }> {
    const [win, options] = splitParent<Record<string, unknown>>(a, b)
    const filePath = (await call<string | null>('dialog.save', { win, ...options })) ?? ''
    return { canceled: !filePath, filePath }
  },
})

// ---------------------------------------------------------------- shell

export const shell = lenient('shell', {
  async openExternal(url: string): Promise<void> {
    await call('shell.openExternal', { url })
  },
  async openPath(path: string): Promise<string> {
    try {
      await call('shell.openPath', { path })
      return ''
    } catch (error) {
      return (error as Error).message
    }
  },
  showItemInFolder(path: string): void {
    void call('shell.showItemInFolder', { path })
  },
  async trashItem(path: string): Promise<void> {
    await call('shell.trashItem', { path })
  },
  beep(): void {},
})

// ---------------------------------------------------------------- clipboard

let clipboardText = ''
export const clipboard = lenient('clipboard', {
  readText(): string {
    return clipboardText
  },
  writeText(text: string): void {
    clipboardText = text
    void call('clipboard.writeText', { text }).catch(() => {})
  },
  readHTML(): string {
    return ''
  },
  readBuffer(): Buffer {
    return Buffer.alloc(0)
  },
  writeBuffer(): void {},
  write(data: { text?: string }): void {
    if (typeof data?.text === 'string') this.writeText(data.text)
  },
  readImage(): NativeImage {
    return new NativeImage(Buffer.alloc(0))
  },
  availableFormats(): string[] {
    return clipboardText ? ['text/plain'] : []
  },
  clear(): void {
    clipboardText = ''
  },
})

// ---------------------------------------------------------------- nativeImage

/** Enough of nativeImage for PNG/JPEG buffers passing through unchanged. */
export class NativeImage {
  constructor(private readonly data: Buffer) {}
  isEmpty(): boolean {
    return this.data.length === 0
  }
  toPNG(): Buffer {
    return this.data
  }
  toJPEG(): Buffer {
    return this.data
  }
  toDataURL(): string {
    const mime = this.data[0] === 0xff ? 'image/jpeg' : 'image/png'
    return `data:${mime};base64,${this.data.toString('base64')}`
  }
  getSize(): { width: number; height: number } {
    return imageSize(this.data)
  }
  getAspectRatio(): number {
    const { width, height } = this.getSize()
    return height ? width / height : 1
  }
  resize(): NativeImage {
    stubbed('nativeImage.resize')
    return this
  }
  crop(): NativeImage {
    stubbed('nativeImage.crop')
    return this
  }
  toBitmap(): Buffer {
    stubbed('nativeImage.toBitmap')
    return Buffer.alloc(0)
  }
  getBitmap(): Buffer {
    return this.toBitmap()
  }
}

function imageSize(data: Buffer): { width: number; height: number } {
  if (data.length > 24 && data.readUInt32BE(0) === 0x89504e47) {
    return { width: data.readUInt32BE(16), height: data.readUInt32BE(20) }
  }
  if (data.length > 4 && data[0] === 0xff && data[1] === 0xd8) {
    let i = 2
    while (i + 9 < data.length) {
      if (data[i] !== 0xff) break
      const marker = data[i + 1]
      const length = data.readUInt16BE(i + 2)
      if (
        marker >= 0xc0 &&
        marker <= 0xcf &&
        marker !== 0xc4 &&
        marker !== 0xc8 &&
        marker !== 0xcc
      ) {
        return { height: data.readUInt16BE(i + 5), width: data.readUInt16BE(i + 7) }
      }
      i += 2 + length
    }
  }
  return { width: 0, height: 0 }
}

export const nativeImage = lenient('nativeImage', {
  createFromBuffer(buffer: Buffer): NativeImage {
    return new NativeImage(Buffer.from(buffer))
  },
  createFromDataURL(url: string): NativeImage {
    const comma = url.indexOf(',')
    return new NativeImage(Buffer.from(url.slice(comma + 1), 'base64'))
  },
  createEmpty(): NativeImage {
    return new NativeImage(Buffer.alloc(0))
  },
  createFromPath(path: string): NativeImage {
    try {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      return new NativeImage(require('node:fs').readFileSync(path) as Buffer)
    } catch {
      return new NativeImage(Buffer.alloc(0))
    }
  },
  createFromBitmap(): NativeImage {
    stubbed('nativeImage.createFromBitmap')
    return new NativeImage(Buffer.alloc(0))
  },
  async createThumbnailFromPath(): Promise<NativeImage> {
    return new NativeImage(Buffer.alloc(0))
  },
})

// ---------------------------------------------------------------- the rest

const display = {
  id: 1,
  bounds: { x: 0, y: 0, width: 1920, height: 1080 },
  workArea: { x: 0, y: 0, width: 1920, height: 1080 },
  workAreaSize: { width: 1920, height: 1080 },
  size: { width: 1920, height: 1080 },
  scaleFactor: 2,
}
export const screen = lenient('screen', {
  getPrimaryDisplay: () => display,
  getAllDisplays: () => [display],
  getDisplayMatching: () => display,
  getDisplayNearestPoint: () => display,
  getCursorScreenPoint: () => ({ x: 0, y: 0 }),
})

export const nativeTheme = lenient(
  'nativeTheme',
  Object.assign(new EventEmitter(), {
    shouldUseDarkColors: false,
    themeSource: 'system',
  }),
)

export const systemPreferences = lenient('systemPreferences', {
  getMediaAccessStatus: () => 'not-determined',
  askForMediaAccess: async () => false,
  getAccentColor: () => '0a84ffff',
  getUserDefault: () => undefined,
})

class FakeMenu {
  items: unknown[] = []
  static buildFromTemplate(template: unknown[]): FakeMenu {
    const menu = new FakeMenu()
    menu.items = template
    return menu
  }
  static setApplicationMenu(): void {}
  static getApplicationMenu(): FakeMenu | null {
    return null
  }
  append(item: unknown): void {
    this.items.push(item)
  }
  popup(): void {
    stubbed('Menu.popup')
  }
  closePopup(): void {}
  getMenuItemById(): null {
    return null
  }
}
export const Menu = FakeMenu
export class MenuItem {
  constructor(readonly options: unknown) {}
}

export const protocol = lenient('protocol', {
  handle(): void {},
  registerSchemesAsPrivileged(): void {},
  isProtocolHandled: () => false,
})
export const session = lenient('session', {
  defaultSession: lenient('session.defaultSession', {
    resolveProxy: async () => 'DIRECT',
    setPermissionRequestHandler(): void {},
    setPermissionCheckHandler(): void {},
    on(): void {},
  }),
  fromPartition: () => lenient('session.partition', {}),
})
export const net = lenient('net', {
  fetch: (input: string | URL | Request, init?: RequestInit) => fetch(input, init),
  isOnline: () => true,
})
export const powerMonitor = lenient('powerMonitor', new EventEmitter())
export const powerSaveBlocker = lenient('powerSaveBlocker', {
  start: () => 0,
  stop(): void {},
})
export const globalShortcut = lenient('globalShortcut', {})
export const desktopCapturer = lenient('desktopCapturer', { getSources: async () => [] })
export const safeStorage = lenient('safeStorage', {
  isEncryptionAvailable: () => false,
  encryptString: (s: string) => Buffer.from(s),
  decryptString: (b: Buffer) => b.toString(),
})
export const crashReporter = lenient('crashReporter', {})
export const autoUpdater = lenient('autoUpdater', new EventEmitter())
export const contentTracing = lenient('contentTracing', {})
export const utilityProcess = lenient('utilityProcess', {})
export const inAppPurchase = lenient('inAppPurchase', {})
export const pushNotifications = lenient('pushNotifications', {})
export class Notification extends EventEmitter {
  static isSupported(): boolean {
    return false
  }
  show(): void {}
  close(): void {}
}
export class Tray extends EventEmitter {}
export class TouchBar {}
export class ShareMenu {}
export const MessageChannelMain = class {}

// renderer-side names some shared barrels import; never called in the sidecar
export const ipcRenderer = lenient('ipcRenderer', new EventEmitter())
export const contextBridge = lenient('contextBridge', { exposeInMainWorld(): void {} })
export const webUtils = lenient('webUtils', { getPathForFile: () => '' })
export const webFrame = lenient('webFrame', {})

const electron = {
  app,
  BrowserWindow,
  BaseWindow,
  BrowserView,
  WebContentsView,
  webContents,
  ipcMain,
  dialog,
  shell,
  clipboard,
  nativeImage,
  screen,
  nativeTheme,
  systemPreferences,
  Menu,
  MenuItem,
  protocol,
  session,
  net,
  powerMonitor,
  powerSaveBlocker,
  globalShortcut,
  desktopCapturer,
  safeStorage,
  crashReporter,
  autoUpdater,
  contentTracing,
  utilityProcess,
  inAppPurchase,
  pushNotifications,
  Notification,
  Tray,
  TouchBar,
  ShareMenu,
  MessageChannelMain,
  ipcRenderer,
  contextBridge,
  webUtils,
  webFrame,
}
export default electron
