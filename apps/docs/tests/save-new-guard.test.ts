import { trustedIpcEvent } from '../../../fixtures/trusted-ipc-event'
// @vitest-environment node
import { existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve, sep } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'

type IpcHandler = (...args: unknown[]) => unknown
const state = vi.hoisted(() => ({
  root: '',
  handlers: new Map<string, IpcHandler>(),
}))

vi.mock('electron', () => ({
  app: {
    isPackaged: true,
    whenReady: () => new Promise<void>(() => {}),
    getPath: (name: string) => join(state.root, name),
    getAppPath: () => state.root,
    getVersion: () => '0.1',
    getName: () => 'DTOffice',
    on: vi.fn(),
  },
  BrowserWindow: class {
    static getFocusedWindow() {
      return null
    }
    static fromWebContents() {
      return null
    }
    static getAllWindows() {
      return []
    }
  },
  WebContentsView: class {},
  Menu: { buildFromTemplate: () => ({}), setApplicationMenu: vi.fn() },
  dialog: { showSaveDialog: vi.fn() },
  ipcMain: {
    handle: (name: string, handler: IpcHandler) => state.handlers.set(name, handler),
    on: vi.fn(),
    removeHandler: vi.fn(),
  },
  shell: {},
  clipboard: {},
  nativeTheme: { on: vi.fn() },
  safeStorage: { isEncryptionAvailable: () => false },
}))

beforeEach(() => {
  vi.resetModules()
  state.handlers.clear()
  state.root = mkdtempSync(join(tmpdir(), 'docs-save-new-guard-'))
  mkdirSync(join(state.root, 'documents'), { recursive: true })
  mkdirSync(join(state.root, 'userData'), { recursive: true })
})

afterEach(() => {
  rmSync(state.root, { recursive: true, force: true })
})

describe('docs:save-new filename & directory containment guard', () => {
  it('sanitizes path traversal, separators, control chars, and Windows reserved names', async () => {
    const { sanitizeNewDocFileName, safeNewDocPathIn } = await import('../src/main/docs-main')

    const dir = join(state.root, 'documents', 'DTOffice')
    mkdirSync(dir, { recursive: true })

    expect(sanitizeNewDocFileName('Report 2026.docx')).toBe('Report 2026.docx')
    expect(sanitizeNewDocFileName('../../../../etc/passwd')).toBe('passwd')
    expect(sanitizeNewDocFileName('..\\..\\evil.docx')).toBe('evil.docx')
    expect(sanitizeNewDocFileName('..')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('../..')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('a/b/')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('bad\x00\x1fname.docx')).toBe('bad__name.docx')
    expect(sanitizeNewDocFileName('CON')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('CON.txt')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('con.docx')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('PRN.txt')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('AUX')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('NUL.docx')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('COM1.docx')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('LPT9.docx')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('report.')).toBe('report')
    expect(sanitizeNewDocFileName('report   ')).toBe('report')
    expect(sanitizeNewDocFileName('report.docx . ')).toBe('report.docx')
    expect(sanitizeNewDocFileName('   ')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName('...')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName(`${'a'.repeat(300)}.docx`)).toBe('a'.repeat(200))
    expect(sanitizeNewDocFileName('')).toBe('Untitled.docx')
    expect(sanitizeNewDocFileName(null)).toBe('Untitled.docx')

    for (const payload of [
      '../../../outside.docx',
      '..\\..\\outside.docx',
      '/etc/passwd',
      'C:\\Windows\\System32\\cmd.exe',
      'sub/../escape.docx',
      'CON.docx',
      'CON.txt',
      'trailing.',
      'trailing   ',
      `${'x'.repeat(260)}.docx`,
      '..',
    ]) {
      const target = safeNewDocPathIn(dir, payload)
      expect(dirname(resolve(target))).toBe(resolve(dir))
      expect(resolve(target).startsWith(resolve(dir) + sep)).toBe(true)
    }
  })

  it('keeps docs:save-new writes strictly inside defaultSaveDir even for traversal payloads', async () => {
    const { registerDocsIpc } = await import('../src/main/docs-main')
    registerDocsIpc()
    const handler = state.handlers.get('docs:save-new')
    expect(handler).toBeTypeOf('function')

    const docx = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Hello</w:t></w:r></w:p>' })
    const buf = docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength)

    const outsideTarget = join(state.root, 'outside.docx')
    const sender = {
      id: 99,
      send: vi.fn(),
      isDestroyed: () => false,
      getOwnerBrowserWindow: () => null,
    }
    const res = (await handler!(
      trustedIpcEvent(sender, 'genoffice-app://docs/index.html'),
      '../../../outside.docx',
      buf,
    )) as {
      ok: boolean
      path?: string
      error?: string
    }

    expect(res.ok).toBe(true)
    expect(existsSync(outsideTarget)).toBe(false)
    const expectedDir = resolve(join(state.root, 'documents', 'DTOffice'))
    expect(res.path).toBeTruthy()
    expect(resolve(res.path!).startsWith(expectedDir + sep)).toBe(true)
    expect(readdirSync(expectedDir)).toContain('outside.docx')
  })
})
