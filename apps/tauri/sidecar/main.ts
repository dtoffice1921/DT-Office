// DT Office Lite's Node sidecar: runs the Sheets, Slides and PDF main-process
// modules (the same code the Electron build runs) behind the Tauri shell.
// Each Tauri document window maps to one fake WebContents; the shell forwards
// the IPC channels it does not answer itself and relays what we send back.
import { copyFile } from 'node:fs/promises'
import { join } from 'node:path'

import { normalizeLang, setUiLang } from '@genoffice/i18n'

import { call, decodeValue, encodeValue, onMessage, post, startReading } from './host'
import {
  announcedChannels,
  app,
  BrowserWindow,
  bindNextWebContents,
  configureHost,
  dialog,
  ipcMain,
  makeEvent,
  setFocusedLabel,
  webContents,
  webContentsForLabel,
  type ShellPaths,
} from './electron'

type Kind = 'pdf' | 'sheets' | 'slides'
/** the Word editor: no main-process module here, only its MCP bridge */
/** windows the sidecar only addresses (live MCP, AI replies): nothing to load */
type Observed = 'docs' | 'markdown' | 'html' | 'window'
const OBSERVED = new Set<string>(['docs', 'markdown', 'html', 'window'])
const isObserved = (kind: Kind | Observed): kind is Observed => OBSERVED.has(kind)

const debug = !!process.env.DTO_DEBUG

type Contents = NonNullable<ReturnType<typeof webContentsForLabel>>

/** What the sidecar does for one app: open a window, run a menu command, ask to close. */
interface AppHooks {
  open(path: string | null): void
  /** File menu commands from the Tauri menu: save, save-as, print, export-pdf */
  menu(contents: Contents, command: string): void
  /** Unsaved changes: Save / Don't Save / Cancel; true when the window may close */
  requestClose(contents: Contents): Promise<boolean>
}

/** Document path per window, for flows (PDF Save As) that start from it. */
const pathOf = new Map<string, string>()

/** Each app's module is loaded the first time one of its windows opens. */
const loaders: Record<Kind, () => Promise<AppHooks>> = {
  async pdf() {
    const pdf = await import('../../pdf/src/main/pdf-main')
    pdf.configurePdfRuntime({
      preloadPath: '',
      rendererFile: '',
      openGeneratedPath: (path) => {
        void call('shell.openPath', { path })
        return true
      },
    })
    let savingAs = false
    // the Electron shell's savePdfAs: non-destructive, the original file is never written
    const saveAs = async (contents: Contents): Promise<void> => {
      const current = pathOf.get(contents.label)
      if (!current || savingAs) return
      savingAs = true
      pdf.setPdfSaveAsInFlight(contents as never, true)
      try {
        const picked = await dialog.showSaveDialog(BrowserWindow.fromWebContents(contents), {
          defaultPath: current,
          filters: [{ name: 'PDF', extensions: ['pdf'] }],
        })
        const target = picked.canceled ? '' : picked.filePath
        if (!target || target === current) return
        if (pdf.pdfIsDirty(contents.id)) {
          if (!(await pdf.requestPdfSaveAs(contents as never, target))) return
        } else {
          await copyFile(current, target)
        }
        await call('shell.openPath', { path: target })
      } catch (error) {
        console.error('[sidecar] pdf save as failed:', error)
      } finally {
        savingAs = false
        pdf.setPdfSaveAsInFlight(contents as never, false)
      }
    }
    return {
      open(path) {
        pdf.createPdfView(path)
      },
      menu(contents, command) {
        if (command === 'save') void pdf.flushPdfSave(contents as never)
        else if (command === 'save-as') void saveAs(contents)
        else if (command === 'print') pdf.sendPdfPrintRequest(contents as never)
      },
      requestClose: (contents) =>
        pdf.requestPdfClose(contents as never, BrowserWindow.fromWebContents(contents) as never),
    }
  },
  async sheets() {
    const sheets = await import('../../sheets/src/main/sheets-main')
    // open / Save As / first save: the window (title, MCP document list) follows the file
    sheets.setSheetsWorkbookOpenedHook((contents, path) => followPath(contents, path))
    sheets.configureSheetsRuntime({
      preloadPath: '',
      rendererFile: '',
      sidecarPath: join(process.resourcesPath, 'native', 'xlsx-sidecar'),
      openGeneratedPath: (path) => {
        void call('shell.openPath', { path })
        return true
      },
    })
    return {
      open(path) {
        if (!path) sheets.setSheetsNewBlank()
        const view = sheets.createSheetsView({ includeAiHandlers: false, openingWorkbook: !!path })
        if (path) sheets.queueWorkbookForView(view.webContents as never, path)
        sheets.setActiveSheetsWebContents(view.webContents as never)
      },
      menu(contents, command) {
        contents.send('menu:action', command)
      },
      requestClose: (contents) =>
        sheets.requestSheetsClose(
          contents as never,
          BrowserWindow.fromWebContents(contents) as never,
        ),
    }
  },
  async slides() {
    const slides = await import('../../slides/src/main/slides-main')
    const state = await import('../../slides/src/main/session-state')
    state.configureSlidesRuntime({
      preloadPath: '',
      rendererFilePath: '',
      openGeneratedPath: (path) => {
        void call('shell.openPath', { path })
        return true
      },
    })
    slides.setSlidesOpenedHook((contents, path) => followPath(contents, path))
    return {
      open(path) {
        const view = slides.createSlidesView(path)
        state.setActiveSlidesWebContents(view.webContents as never)
      },
      menu(contents, command) {
        contents.send('slides:menu', command)
      },
      requestClose: (contents) =>
        slides.requestSlidesClose(
          contents as never,
          BrowserWindow.fromWebContents(contents) as never,
        ),
    }
  },
}

/** Tell the shell a window's document now lives at `path`. */
function followPath(contents: unknown, path: string): void {
  const win = (contents as { label?: string } | null | undefined)?.label
  if (win && path) void call('window.setPath', { win, path })
}

const apps = new Map<Kind, Promise<AppHooks>>()
const kindOf = new Map<string, Kind>()
/** messages for a window that arrive while its app module is still loading */
const waiting = new Map<string, Array<Record<string, unknown>>>()

/** A Word window: a WebContents for the live MCP server to address, nothing to load. */
function observe(win: string, path: string | null): void {
  if (webContentsForLabel(win)) return
  bindNextWebContents(win)
  new BrowserWindow()
  if (path) pathOf.set(win, path)
}

async function open(win: string, kind: Kind | Observed, path: string | null): Promise<void> {
  if (isObserved(kind)) {
    observe(win, path)
    return
  }
  kindOf.set(win, kind)
  waiting.set(win, waiting.get(win) ?? [])
  try {
    let hooks = apps.get(kind)
    if (!hooks) {
      hooks = loaders[kind]()
      apps.set(kind, hooks)
    }
    const app = await hooks
    if (path) pathOf.set(win, path)
    bindNextWebContents(win)
    app.open(path)
    if (!webContentsForLabel(win)) throw new Error(`no view was created for ${kind}`)
    // channels registered while the module loaded go to the shell first
    post({ t: 'channels', channels: announcedChannels() })
  } catch (error) {
    console.error(`[sidecar] open ${kind} failed:`, error)
  }
  const queued = waiting.get(win) ?? []
  waiting.delete(win)
  for (const message of queued) handle(message)
}

/** the AI handlers (sidecar/ai.ts), registered once the modules have loaded */
let aiReady: Promise<void> = Promise.resolve()
const AI_PREFIXES = ['ai:', 'project:', 'kb:']

async function invoke(id: number, win: string, channel: string, args: unknown[]): Promise<void> {
  try {
    const sender = webContentsForLabel(win)
    if (!sender) throw new Error(`no document window '${win}' in the sidecar`)
    // the AI handlers register in steps and Lite's overrides come last: wait
    // for all of them, or an early call could reach a desktop-only handler
    if (AI_PREFIXES.some((p) => channel.startsWith(p))) await aiReady
    const handler = ipcMain.handlers.get(channel)
    if (!handler) {
      throw new Error(`tauri-compat: channel '${channel}' is not ported to the Tauri build yet`)
    }
    const value = await handler(makeEvent(sender), ...(decodeValue(args) as unknown[]))
    post({ t: 'result', id, ok: true, value: encodeValue(value) })
  } catch (error) {
    if (debug) console.error(`[sidecar] ${channel} failed:`, error)
    post({
      t: 'result',
      id,
      ok: false,
      error: error instanceof Error ? error.message : String(error),
    })
  }
}

async function closeRequest(id: number, win: string): Promise<void> {
  let ok = true
  try {
    const contents = webContentsForLabel(win)
    const kind = kindOf.get(win)
    const app = kind ? await apps.get(kind) : undefined
    if (contents && app) ok = await app.requestClose(contents)
  } catch (error) {
    console.error('[sidecar] close request failed:', error)
    ok = false
  }
  post({ t: 'result', id, ok: true, value: ok })
}

function send(win: string, channel: string, args: unknown[]): void {
  const sender = webContentsForLabel(win)
  if (process.env.DTO_DEBUG)
    console.error(`[sidecar] send ${win} ${channel}${sender ? '' : ' (no window)'}`)
  if (!sender) return
  const event = makeEvent(sender)
  try {
    ipcMain.emit(channel, event, ...(decodeValue(args) as unknown[]))
  } catch (error) {
    console.error(`[sidecar] send ${channel} failed:`, error)
  }
}

function handle(message: Record<string, unknown>): void {
  const win = typeof message.win === 'string' ? message.win : ''
  if (win && waiting.has(win) && message.t !== 'open') {
    waiting.get(win)!.push(message)
    return
  }
  switch (message.t) {
    case 'init': {
      const paths = (message.paths ?? {}) as ShellPaths
      if (paths.resources) {
        ;(process as { resourcesPath?: string }).resourcesPath = paths.resources
      }
      configureHost({
        paths,
        version: message.version as string | undefined,
        locale: message.locale as string | undefined,
      })
      // the apps set this in app.whenReady(), which the sidecar never runs;
      // without it their dialogs fall back to the package default (Chinese)
      setUiLang(normalizeLang(process.env.GENOFFICE_LANG ?? app.getLocale()))
      aiReady = import('./ai')
        .then((ai) =>
          ai.startAi({
            senderFile: (id) => {
              const label = webContents.fromId(id)?.label
              return label ? pathOf.get(label) : undefined
            },
          }),
        )
        .catch((error) => console.error('[sidecar] AI failed to start:', error))
      post({ t: 'ready', channels: announcedChannels() })
      const socket = (message.paths as { liveSocket?: string } | undefined)?.liveSocket
      if (socket && !process.env.DTO_NO_LIVE_MCP) {
        void import('./live-mcp')
          .then((live) => live.startLiveMcp(socket, app.getVersion()))
          .catch((error) => console.error('[sidecar] live MCP failed to start:', error))
      }
      break
    }
    case 'open':
      void open(win, message.kind as Kind | Observed, (message.path as string | null) ?? null)
      break
    case 'invoke':
      void invoke(
        message.id as number,
        win,
        message.channel as string,
        (message.args as unknown[]) ?? [],
      )
      break
    case 'send':
      send(win, message.channel as string, (message.args as unknown[]) ?? [])
      break
    case 'menu': {
      const contents = webContentsForLabel(win)
      const kind = kindOf.get(win)
      if (contents && kind) {
        void apps.get(kind)?.then((app) => app.menu(contents, message.command as string))
      }
      break
    }
    case 'close-request':
      void closeRequest(message.id as number, win)
      break
    case 'focus':
      setFocusedLabel(win)
      break
    case 'close':
      webContentsForLabel(win)?.destroy()
      kindOf.delete(win)
      pathOf.delete(win)
      break
    default:
      if (debug) console.error(`[sidecar] unknown message ${String(message.t)}`)
  }
}

process.on('uncaughtException', (error) => console.error('[sidecar] uncaught:', error))
process.on('unhandledRejection', (error) => console.error('[sidecar] unhandled rejection:', error))

onMessage(handle)
startReading()
