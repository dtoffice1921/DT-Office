import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, beforeEach, describe, expect, it, vi } from 'vitest'

const tempUserData = mkdtempSync(join(tmpdir(), 'genoffice-ipc-idempotency-'))

type EventEntry =
  | { type: 'handle'; channel: string }
  | { type: 'new-view'; wcId: number }
  | { type: 'load-url'; wcId: number; url: string }

const mockState = vi.hoisted(() => {
  const handlers = new Map<string, (...args: unknown[]) => unknown>()
  const events: EventEntry[] = []
  let nextWcId = 1

  const makeWebContents = () => {
    const id = nextWcId++
    return {
      id,
      isDestroyed: () => false,
      on: vi.fn(),
      once: vi.fn(),
      send: vi.fn(),
      setWindowOpenHandler: vi.fn(),
      loadURL: vi.fn(async (url: string) => {
        events.push({ type: 'load-url', wcId: id, url })
      }),
      loadFile: vi.fn(async (url: string) => {
        events.push({ type: 'load-url', wcId: id, url })
      }),
      close: vi.fn(),
      focus: vi.fn(),
      getURL: () => '',
      mainFrame: { frames: [], framesInSubtree: [] },
      session: null as unknown,
      debugger: { isAttached: () => false, attach: vi.fn(), detach: vi.fn(), on: vi.fn() },
    }
  }

  return {
    handlers,
    events,
    makeWebContents,
    resetNextId: () => {
      nextWcId = 1
    },
  }
})

vi.mock('../../slides/src/main/shaped-metrics', () => ({}))
vi.mock('electron', () => {
  const { handlers, events, makeWebContents } = mockState
  const fakeSession = {
    protocol: {
      handle: vi.fn(),
      registerStringProtocol: vi.fn(),
    },
    webRequest: {
      onBeforeRequest: vi.fn(),
      onHeadersReceived: vi.fn(),
      onBeforeRedirect: vi.fn(),
    },
    setPermissionRequestHandler: vi.fn(),
    setPermissionCheckHandler: vi.fn(),
    setDisplayMediaRequestHandler: vi.fn(),
    setSpellCheckerLanguages: vi.fn(),
  }

  class MockBrowserWindow {
    webContents = makeWebContents()
    isDestroyed = () => false
    isMinimized = () => false
    isFullScreen = () => false
    isSimpleFullScreen = () => false
    show = vi.fn()
    focus = vi.fn()
    restore = vi.fn()
    close = vi.fn()
    destroy = vi.fn()
    on = vi.fn()
    once = vi.fn()
    setFullScreenable = vi.fn()
    setSimpleFullScreen = vi.fn()
    getBounds = () => ({ x: 0, y: 0, width: 1200, height: 800 })
    static getAllWindows = () => []
    static getFocusedWindow = () => null
    static fromWebContents = () => null
  }

  class MockWebContentsView {
    webContents = makeWebContents()
    setBounds = vi.fn()
    setVisible = vi.fn()
    setBackgroundColor = vi.fn()
    constructor() {
      events.push({ type: 'new-view', wcId: this.webContents.id })
    }
  }

  const app = {
    isPackaged: false,
    name: 'DTOffice',
    getPath: vi.fn((name: string) => (name === 'temp' ? tmpdir() : tempUserData)),
    getAppPath: vi.fn(() => process.cwd()),
    getVersion: vi.fn(() => '1.0.7'),
    getLocale: vi.fn(() => 'en-US'),
    getSystemLocale: vi.fn(() => 'en-US'),
    whenReady: vi.fn(() => Promise.resolve()),
    on: vi.fn(),
    once: vi.fn(),
    quit: vi.fn(),
    exit: vi.fn(),
    setAccessibilitySupportEnabled: vi.fn(),
    requestSingleInstanceLock: vi.fn(() => true),
  }

  const ipcMain = {
    handle(channel: string, listener: (...args: unknown[]) => unknown) {
      if (handlers.has(channel)) {
        throw new Error(`Attempted to register a second handler for '${channel}'`)
      }
      handlers.set(channel, listener)
      events.push({ type: 'handle', channel })
    },
    removeHandler(channel: string) {
      handlers.delete(channel)
    },
    on: vi.fn(),
    once: vi.fn(),
    removeAllListeners: vi.fn(),
    removeListener: vi.fn(),
  }

  return {
    app,
    BrowserWindow: MockBrowserWindow,
    WebContentsView: MockWebContentsView,
    ipcMain,
    safeStorage: {
      isEncryptionAvailable: () => true,
      encryptString: (s: string) => Buffer.from(s, 'utf8'),
      decryptString: (b: Buffer) => b.toString('utf8'),
    },
    protocol: {
      registerSchemesAsPrivileged: vi.fn(),
      handle: vi.fn(),
      registerFileProtocol: vi.fn(),
      isProtocolHandled: vi.fn(() => false),
    },
    session: {
      defaultSession: fakeSession,
      fromPartition: () => fakeSession,
    },
    net: { fetch: vi.fn() },
    shell: { openExternal: vi.fn(), showItemInFolder: vi.fn() },
    dialog: { showOpenDialog: vi.fn(), showSaveDialog: vi.fn(), showMessageBox: vi.fn() },
    Menu: {
      setApplicationMenu: vi.fn(),
      buildFromTemplate: vi.fn(() => ({ popup: vi.fn() })),
      getApplicationMenu: vi.fn(() => null),
    },
    screen: {
      getAllDisplays: () => [],
      getPrimaryDisplay: () => ({ id: 1, bounds: { x: 0, y: 0, width: 1440, height: 900 } }),
      getDisplayMatching: () => ({ id: 1, bounds: { x: 0, y: 0, width: 1440, height: 900 } }),
    },
    nativeTheme: { themeSource: 'system', shouldUseDarkColors: false, on: vi.fn() },
    nativeImage: { createFromPath: vi.fn(() => ({ isEmpty: () => true })) },
    clipboard: { readText: vi.fn(() => ''), writeText: vi.fn() },
    desktopCapturer: { getSources: vi.fn(async () => []) },
    webContents: { getAllWebContents: () => [], fromId: () => null },
    webFrameMain: { fromId: () => null },
  }
})

afterAll(() => {
  rmSync(tempUserData, { recursive: true, force: true })
})

describe('real IPC registration idempotency and embedded view ordering', () => {
  beforeEach(() => {
    vi.resetModules()
    mockState.handlers.clear()
    mockState.events.length = 0
    mockState.resetNextId()
  })

  it('calling every module register*Ipc function twice never throws duplicate ipcMain.handle errors', async () => {
    const docs = await import('../../docs/src/main/docs-main')
    const zotero = await import('../../docs/src/main/zotero-ipc')
    const sheets = await import('../../sheets/src/main/sheets-main')
    const slides = await import('../../slides/src/main/slides-main')
    const slidesAi = await import('../../slides/src/main/ai-ipc')
    const slidesAttach = await import('../../slides/src/main/attachments-ipc')
    const slidesPresenter = await import('../../slides/src/main/presenter-show')
    const pdf = await import('../../pdf/src/main/pdf-main')
    const markdown = await import('../../markdown/src/main/markdown-main')
    const html = await import('../../html/src/main/html-main')
    const htmlSearch = await import('../../html/src/main/ai-search-ipc')

    // Docs IPCs called twice
    expect(() => {
      docs.registerProjectIpc()
      docs.registerProjectIpc()
      docs.registerDocsIpc()
      docs.registerDocsIpc()
      zotero.registerZoteroIpc()
      zotero.registerZoteroIpc()
      docs.registerAiIpc()
      docs.registerAiIpc()
    }).not.toThrow()

    // Slides module IPCs called twice (shares strict ipcMain after clearing shared channels)
    expect(() => {
      slides.registerSlidesIpc()
      slides.registerSlidesIpc()
      slidesAi.registerSlidesOnlyAiIpc()
      slidesAi.registerSlidesOnlyAiIpc()
      slidesAttach.registerAttachmentIpc()
      slidesAttach.registerAttachmentIpc()
      slidesPresenter.registerPresenterIpc()
      slidesPresenter.registerPresenterIpc()
    }).not.toThrow()

    // Sheets core IPC in shell context, plus standalone AI/project IPCs in fresh strict ipcMain
    expect(() => {
      sheets.registerSheetsIpc()
      sheets.registerSheetsIpc()
    }).not.toThrow()

    // Standalone IPC groups (each runs in its own Electron process in standalone mode)
    for (const runTwice of [
      () => {
        sheets.registerSheetsAiIpc()
        sheets.registerSheetsAiIpc()
        sheets.registerProjectIpc()
        sheets.registerProjectIpc()
      },
      () => {
        slidesAi.registerAiIpc()
        slidesAi.registerAiIpc()
        slides.registerProjectIpc()
        slides.registerProjectIpc()
      },
      () => {
        pdf.registerPdfIpc()
        pdf.registerPdfIpc()
        pdf.registerPdfStandaloneAiSettingsIpc()
        pdf.registerPdfStandaloneAiSettingsIpc()
      },
      () => {
        markdown.registerMarkdownIpc()
        markdown.registerMarkdownIpc()
        markdown.registerMarkdownStandaloneAiSettingsIpc()
        markdown.registerMarkdownStandaloneAiSettingsIpc()
      },
      () => {
        html.registerHtmlIpc()
        html.registerHtmlIpc()
        html.registerHtmlStandaloneAiSettingsIpc()
        html.registerHtmlStandaloneAiSettingsIpc()
        htmlSearch.registerHtmlAiSearchIpc()
        htmlSearch.registerHtmlAiSearchIpc()
      },
    ]) {
      mockState.handlers.clear()
      expect(runTwice).not.toThrow()
    }
  })

  it('calling shell auxiliary register*Ipc helpers twice never throws duplicate ipcMain.handle errors', async () => {
    const aiNaming = await import('../src/main/ai-naming-service')
    const integrations = await import('../src/main/integrations-ipc')
    const userCli = await import('../src/main/user-cli')
    const pdf2w = await import('../src/main/pdf2w-service')
    await import('../src/main/update-window')

    expect(() => {
      aiNaming.registerAiNamingIpc(() => 'en')
      aiNaming.registerAiNamingIpc(() => 'vi')
      integrations.registerIntegrationsIpc({
        settingsPath: () => join(tempUserData, 'app-settings.json'),
        window: () => null,
        cliDir: tempUserData,
        skillPath: join(tempUserData, 'SKILL.md'),
        cliPackageJson: join(tempUserData, 'package.json'),
        recommendedSkillsDir: tempUserData,
      })
      integrations.registerIntegrationsIpc({
        settingsPath: () => join(tempUserData, 'app-settings.json'),
        window: () => null,
        cliDir: tempUserData,
        skillPath: join(tempUserData, 'SKILL.md'),
        cliPackageJson: join(tempUserData, 'package.json'),
        recommendedSkillsDir: tempUserData,
      })
      userCli.registerUserSkillsIpc({
        cliRunner: () => ({ run: vi.fn() }) as never,
        folderRoots: () => [],
        senderFile: () => undefined,
      })
      userCli.registerUserSkillsIpc({
        cliRunner: () => ({ run: vi.fn() }) as never,
        folderRoots: () => [],
        senderFile: () => undefined,
      })
      pdf2w.registerPdf2wIpc({
        getDefaultSaveDir: () => tempUserData,
        recordRecentFile: vi.fn(),
        getShellWindow: () => null,
      })
      pdf2w.registerPdf2wIpc({
        getDefaultSaveDir: () => tempUserData,
        recordRecentFile: vi.fn(),
        getShellWindow: () => null,
      })
    }).not.toThrow()
  })

  it('registers all embedded shell IPC handlers strictly before creating WebContentsView or loading URLs for all 6 modules', async () => {
    const docs = await import('../../docs/src/main/docs-main')
    const sheets = await import('../../sheets/src/main/sheets-main')
    const slides = await import('../../slides/src/main/slides-main')
    const pdf = await import('../../pdf/src/main/pdf-main')
    const markdown = await import('../../markdown/src/main/markdown-main')
    const html = await import('../../html/src/main/html-main')

    // Replicate shell startup setup before opening any embedded module tab
    docs.registerProjectIpc()
    docs.registerDocsIpc()
    docs.registerAiIpc()

    const preload = join(tempUserData, 'preload.js')
    docs.configureDocsRuntime?.({ preloadPath: preload, rendererUrl: 'app://docs' } as never)
    sheets.configureSheetsRuntime({ preloadPath: preload, rendererUrl: 'app://sheets' })
    slides.configureSlidesRuntime({ preloadPath: preload, rendererDevUrl: 'app://slides' } as never)
    pdf.configurePdfRuntime({ preloadPath: preload, rendererUrl: 'app://pdf' })
    markdown.configureMarkdownRuntime({ preloadPath: preload, rendererUrl: 'app://markdown' })
    html.configureHtmlRuntime({ preloadPath: preload, rendererUrl: 'app://html' })

    // Open multiple tabs/views (including shell's includeAiHandlers: false path for sheets and reopened tabs)
    const views = [
      { kind: 'docs', view: docs.createDocsView() },
      { kind: 'sheets', view: sheets.createSheetsView({ includeAiHandlers: false }) },
      {
        kind: 'sheets-2',
        view: sheets.createSheetsView({ includeAiHandlers: false, openingWorkbook: true }),
      },
      { kind: 'slides', view: slides.createSlidesView() },
      { kind: 'pdf', view: pdf.createPdfView() },
      { kind: 'markdown', view: markdown.createMarkdownView() },
      { kind: 'html', view: html.createHtmlView() },
    ]
    expect(views).toHaveLength(7)

    // Verify per-view IPC ordering: for every module's first WebContentsView, its module IPC handlers
    // were registered strictly BEFORE `new WebContentsView` and BEFORE `loadURL`.
    const firstNewViewIdxFor = (wcId: number) =>
      mockState.events.findIndex((e) => e.type === 'new-view' && e.wcId === wcId)
    const firstHandleIdxFor = (prefix: string) =>
      mockState.events.findIndex((e) => e.type === 'handle' && e.channel.startsWith(prefix))
    const firstLoadIdxFor = (wcId: number) =>
      mockState.events.findIndex((e) => e.type === 'load-url' && e.wcId === wcId)

    for (const [idx, prefix] of [
      [0, 'docs:'],
      [1, 'sheets:'],
      [3, 'slides:'],
      [4, 'pdf:'],
      [5, 'markdown:'],
      [6, 'html:'],
    ] as const) {
      const wcId = views[idx].view.webContents.id
      const handleIdx = firstHandleIdxFor(prefix)
      const viewIdx = firstNewViewIdxFor(wcId)
      const loadIdx = firstLoadIdxFor(wcId)
      expect(handleIdx).toBeGreaterThan(-1)
      expect(viewIdx).toBeGreaterThan(handleIdx)
      expect(loadIdx).toBeGreaterThan(viewIdx)
    }

    // Shared AI + project channels were registered at shell boot before ANY WebContentsView
    const firstAnyView = mockState.events.findIndex((e) => e.type === 'new-view')
    expect(firstHandleIdxFor('ai:')).toBeLessThan(firstAnyView)
    expect(firstHandleIdxFor('project:')).toBeLessThan(firstAnyView)
  })
})
