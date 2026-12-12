// The live MCP server of DT Office Lite: the Electron shell's MCP tools
// (create_session, apply_ops, open_documents...) driving the documents open in
// the Tauri windows. It listens on a local socket (owner-only); the app's own
// `genoffice mcp` launcher (packages/cli/src/mcp/live.ts) connects to it and
// offers these tools next to the CLI's, so Claude Desktop edits what the user
// has open, as with the Electron build.
//
// Every family bridge is the Electron one: docs and sheets talk to their
// renderer (`<family>:mcp-command` / `-result` / `-ready`), slides drive the
// main-process session. Only the tab manager is replaced, by calls to the
// Rust shell (docs.list, docs.openBlank, docs.close, window.reveal).
import { chmodSync, existsSync, mkdirSync, unlinkSync, writeFileSync } from 'node:fs'
import { connect, createServer, type Server, type Socket } from 'node:net'
import { dirname, join } from 'node:path'

import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js'
import { configuredDefaultSaveDir } from '@genoffice/electron-utils'
import { getUiLang } from '@genoffice/i18n'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'

import { createDocsControl, installDocsBridge } from '../../shell/src/main/mcp/docs-bridge'
import { buildMcpServer, type McpToolDefinition } from '../../shell/src/main/mcp/mcp-server'
import {
  createOpenDocumentsControl,
  createOpenTargetResolver,
} from '../../shell/src/main/mcp/open-documents-bridge'
import { createSheetsControl, installSheetsBridge } from '../../shell/src/main/mcp/sheets-bridge'
import { createSlidesControl } from '../../shell/src/main/mcp/slides-bridge'
import { createDocumentTools, documentDriver } from '../../shell/src/main/mcp/tools/document-tools'
import { createOpenDocumentTools } from '../../shell/src/main/mcp/tools/open-documents-tools'
import { createSessionHost, createSessionTools } from '../../shell/src/main/mcp/tools/session-tools'
import { createSheetsTools, sheetsDriver } from '../../shell/src/main/mcp/tools/sheets-tools'
import { createSlidesTools, slidesDriver } from '../../shell/src/main/mcp/tools/slides-tools'
import type { OpenDocumentTab } from '../../shell/src/shared/tabs-api'
import { authorizeMcpSheetWrite } from '../../sheets/src/main/sheets-main'
import { discardSlidesRecovery } from '../../slides/src/main/slides-main'

import { app, webContents, webContentsForLabel } from './electron'
import { call } from './host'

const debug = !!process.env.DTO_DEBUG
/** a window the shell opened has its WebContents once the sidecar handled its 'open' */
const BIND_TIMEOUT_MS = 15_000

function log(message: string): void {
  if (debug) console.error(message)
}

const list = (): Promise<OpenDocumentTab[]> => call<OpenDocumentTab[]>('docs.list')

const contentsFor = (label: string) => {
  const contents = webContentsForLabel(label)
  return contents && !contents.isDestroyed() ? contents : undefined
}

/** the window label of a WebContents id */
function labelOf(wcId: number): string | undefined {
  const contents = webContents.fromId(wcId)
  return contents && !contents.isDestroyed() ? contents.label : undefined
}

/** Open a blank window of `kind` (or `path`, a fresh file) and answer its WebContents id. */
async function openBlank(kind: 'docs' | 'sheets' | 'slides', path?: string): Promise<number> {
  const label = await call<string>('docs.openBlank', path ? { kind, path } : { kind })
  const deadline = Date.now() + BIND_TIMEOUT_MS
  for (;;) {
    const contents = contentsFor(label)
    if (contents) return contents.id
    if (Date.now() > deadline) throw new Error(`the new ${kind} window did not open`)
    await new Promise((resolve) => setTimeout(resolve, 50))
  }
}

function abandon(wcId: number): void {
  const label = labelOf(wcId)
  if (label) void call('docs.close', { win: label })
}

const UNTITLED_SHEET: Record<string, string> = {
  vi: 'Bảng tính chưa có tiêu đề',
  zh: '未命名表格',
  en: 'Untitled Spreadsheet',
}

/** `dir/name.xlsx`, or `name 2.xlsx`, … when taken. */
function uniqueXlsx(dir: string): string {
  const base = UNTITLED_SHEET[getUiLang()] ?? UNTITLED_SHEET.en
  for (let n = 1; ; n += 1) {
    const path = join(dir, n === 1 ? `${base}.xlsx` : `${base} ${n}.xlsx`)
    if (!existsSync(path)) return path
  }
}

/** backing files of blank workbooks made for MCP sessions, by WebContents id */
const blankSheetPaths = new Map<number, string>()

/**
 * Like the desktop app: the grid only answers MCP once a real workbook is
 * loaded, so a session's new spreadsheet is a blank .xlsx in the save folder.
 */
async function openBlankSheet(dir: string): Promise<number> {
  mkdirSync(dir, { recursive: true })
  const path = uniqueXlsx(dir)
  writeFileSync(path, await blankXlsxBuffer(), { flag: 'wx' })
  try {
    const id = await openBlank('sheets', path)
    blankSheetPaths.set(id, path)
    return id
  } catch (error) {
    try {
      unlinkSync(path)
    } catch {
      // nothing to clean
    }
    throw error
  }
}

function abandonSheet(wcId: number): void {
  const path = blankSheetPaths.get(wcId)
  blankSheetPaths.delete(wcId)
  abandon(wcId)
  if (!path) return
  // the close is asynchronous; drop the empty workbook once the window let go
  setTimeout(() => {
    try {
      if (existsSync(path)) unlinkSync(path)
    } catch {
      // keep it rather than fail the session report
    }
  }, 2_000)
}

function buildTools(version: string): McpToolDefinition[] {
  const defaultSaveDir = () => configuredDefaultSaveDir(app as never)
  const docs = createDocsControl({
    openBlankTab: () => openBlank('docs'),
    authorizeSave: (wcId, filePath) => {
      const win = labelOf(wcId)
      if (win) void call('docs.authorizeSave', { win, path: filePath })
    },
    abandonBlankTab: abandon,
  })
  const slides = createSlidesControl({
    openBlankTab: () => openBlank('slides'),
    abandonBlankTab: abandon,
  })
  const sheets = createSheetsControl({
    openBlankTab: () => openBlankSheet(defaultSaveDir()),
    authorizeSave: authorizeMcpSheetWrite,
    abandonBlankTab: abandonSheet,
  })
  const resolveTarget = createOpenTargetResolver({
    list,
    webContentsFor: contentsFor as never,
    activate: (tabId) => void call('window.reveal', { win: tabId }),
    revealWindow: (tabId) => void call('window.reveal', { win: tabId }),
  })
  const openDocuments = createOpenDocumentsControl({
    list,
    webContentsFor: contentsFor as never,
    // the list it is picked from was read just before: the window exists
    closeTab: (tabId) => {
      void call('docs.close', { win: tabId })
      return true
    },
    defaultSaveDir,
    docs,
    sheets,
    slides,
    slidesDiscard: discardSlidesRecovery as never,
  })
  const host = createSessionHost()
  return [
    ...createSessionTools(
      [documentDriver(docs), slidesDriver(slides), sheetsDriver(sheets)],
      host,
    ),
    ...createDocumentTools(
      {
        version,
        defaultSaveDir,
        background: false,
        openInTab: async (filePath) => {
          await call('shell.openPath', { path: filePath })
        },
        docs,
        extraFormats: ['pptx', 'xlsx'],
        resolveTarget,
      },
      host,
    ),
    ...createSlidesTools({ defaultSaveDir, background: false, slides, resolveTarget }, host),
    ...createSheetsTools({ defaultSaveDir, background: false, sheets, resolveTarget }, host),
    ...createOpenDocumentTools({ defaultSaveDir, control: openDocuments }),
  ]
}

/** Is another DT Office Lite already serving this socket? */
function socketInUse(path: string): Promise<boolean> {
  return new Promise((resolve) => {
    const probe = connect(path)
    probe.once('connect', () => {
      probe.destroy()
      resolve(true)
    })
    probe.once('error', () => resolve(false))
  })
}

/** The tool list, for the launcher to show while the app is closed. */
async function writeToolCache(path: string, version: string): Promise<void> {
  const server = buildMcpServer(buildTools(version), { version })
  const [clientSide, serverSide] = InMemoryTransport.createLinkedPair()
  const client = new Client({ name: 'dt-office-cache', version })
  await server.connect(serverSide)
  await client.connect(clientSide)
  const { tools } = await client.listTools()
  await client.close()
  await server.close()
  writeFileSync(path, JSON.stringify({ version, tools }), { mode: 0o600 })
}

let listening: Server | null = null

export async function startLiveMcp(socketPath: string, version: string): Promise<void> {
  if (listening) return
  installDocsBridge()
  installSheetsBridge()
  mkdirSync(dirname(socketPath), { recursive: true })
  try {
    await writeToolCache(join(dirname(socketPath), 'live-mcp-tools.json'), version)
  } catch (error) {
    console.error('[live-mcp] tool list cache:', error)
  }
  if (existsSync(socketPath)) {
    if (await socketInUse(socketPath)) {
      console.error('[live-mcp] another DT Office is serving the open documents')
      return
    }
    try {
      unlinkSync(socketPath)
    } catch {
      // gone already
    }
  }
  const server = createServer((socket: Socket) => {
    log('[live-mcp] client connected')
    const mcp = buildMcpServer(buildTools(version), { version, logger: log })
    const transport = new StdioServerTransport(socket, socket)
    socket.on('error', () => socket.destroy())
    socket.on('close', () => {
      log('[live-mcp] client left')
      void mcp.close().catch(() => {})
    })
    mcp.connect(transport).catch((error) => {
      console.error('[live-mcp] connect failed:', error)
      socket.destroy()
    })
  })
  await new Promise<void>((resolve, reject) => {
    server.once('error', reject)
    // owner only: the socket is the way into the user's open documents
    const previous = process.umask(0o177)
    server.listen(socketPath, () => {
      process.umask(previous)
      resolve()
    })
  })
  try {
    chmodSync(socketPath, 0o600)
  } catch {
    // the umask already did it
  }
  listening = server
  const cleanup = () => {
    try {
      unlinkSync(socketPath)
    } catch {
      // nothing to remove
    }
  }
  process.once('exit', cleanup)
  log(`[live-mcp] listening on ${socketPath}`)
}
