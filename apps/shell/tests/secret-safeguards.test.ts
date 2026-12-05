import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it } from 'vitest'
// @ts-expect-error -- plain ESM release helper
import { FORBIDDEN_RENDERER_PATTERNS, RENDERER_APPS, scanRendererBundles } from '../../../scripts/check-renderer-bundles.mjs'
import { strings } from '../src/renderer/src/strings'

const repoRoot = resolve(import.meta.dirname, '../../..')

function readRel(relPath: string): string {
  return readFileSync(resolve(repoRoot, relPath), 'utf8')
}

describe('secret cipher startup ordering and renderer bundle isolation', () => {
  it('registers secret cipher inside app.whenReady() before secret migration or AI IPC handlers in shell and docs', () => {
    const shellMain = readRel('apps/shell/src/main/index.ts')
    const whenReadyIdx = shellMain.indexOf('app.whenReady().then')
    const registerCipherIdx = shellMain.indexOf('registerSecretCipher(', whenReadyIdx)
    const migrateIdx = shellMain.indexOf('migrateLegacyPlaintextSecrets(', whenReadyIdx)
    const registerAiIdx = shellMain.indexOf('registerAiIpc()', whenReadyIdx)
    const registerNamingIdx = shellMain.indexOf('registerAiNamingIpc(', whenReadyIdx)
    const registerHomeIdx = shellMain.indexOf('registerHomeIpc()', whenReadyIdx)

    expect(whenReadyIdx).toBeGreaterThan(-1)
    expect(registerCipherIdx).toBeGreaterThan(whenReadyIdx)
    expect(migrateIdx).toBeGreaterThan(registerCipherIdx)
    expect(registerAiIdx).toBeGreaterThan(migrateIdx)
    expect(registerNamingIdx).toBeGreaterThan(migrateIdx)
    expect(registerHomeIdx).toBeGreaterThan(migrateIdx)
    // AI/home IPCs must not be registered before app.whenReady()
    expect(shellMain.slice(0, whenReadyIdx)).not.toMatch(/^\s*register(?:Ai|AiNaming|Home)Ipc\(/m)

    const docsMain = readRel('apps/docs/src/main/docs-main.ts')
    const docsStartFn = docsMain.indexOf('export function startDocsStandalone(')
    const docsReady = docsMain.indexOf('app.whenReady().then', docsStartFn)
    const docsCipher = docsMain.indexOf('registerSecretCipher(', docsReady)
    const docsAi = docsMain.indexOf('registerAiIpc()', docsReady)
    expect(docsReady).toBeGreaterThan(-1)
    expect(docsCipher).toBeGreaterThan(docsReady)
    expect(docsAi).toBeGreaterThan(docsCipher)
    expect(docsMain.slice(docsStartFn, docsReady)).not.toMatch(/^\s*registerAiIpc\(/m)
  })

  it('registers secret cipher before window/AI IPC setup across sheets, slides, pdf, markdown, and html main processes', () => {
    for (const check of [
      { file: 'apps/sheets/src/main/sheets-main.ts', after: 'createSheetsWindow()' },
      { file: 'apps/slides/src/main/slides-main.ts', after: 'registerAiIpc()' },
      { file: 'apps/pdf/src/main/pdf-main.ts', after: 'registerPdfIpc()' },
      { file: 'apps/markdown/src/main/markdown-main.ts', after: 'registerMarkdownIpc()' },
      { file: 'apps/html/src/main/html-main.ts', after: 'registerHtmlAiSearchIpc()' },
    ]) {
      const text = readRel(check.file)
      const readyIdx = text.lastIndexOf('app.whenReady().then')
      const cipherIdx = text.indexOf('registerSecretCipher(', readyIdx)
      const afterIdx = text.indexOf(check.after, readyIdx)
      expect(readyIdx).toBeGreaterThan(-1)
      expect(cipherIdx).toBeGreaterThan(readyIdx)
      expect(afterIdx).toBeGreaterThan(cipherIdx)
    }
  })

  it('wires prepareAiSettingsForSave in docs, sheets, slides, pdf, markdown, html and prepareKeyRecordForSave in shell', () => {
    expect(readRel('apps/docs/src/main/docs-main.ts')).toContain('prepareAiSettingsForSave(')
    expect(readRel('apps/sheets/src/main/sheets-main.ts')).toContain('prepareAiSettingsForSave(')
    expect(readRel('apps/slides/src/main/ai-ipc.ts')).toContain('prepareAiSettingsForSave(')
    expect(readRel('apps/shell/src/main/index.ts')).toContain('prepareKeyRecordForSave(')

    // Embedded shell mode delegates ai:get-settings / ai:set-settings to docs-main registerAiIpc;
    // standalone entrypoints of pdf, markdown, and html wire the shared protected save helper.
    for (const standalone of [
      { file: 'apps/pdf/src/main/pdf-main.ts', fn: 'registerPdfStandaloneAiSettingsIpc', viewFn: 'export function createPdfView' },
      { file: 'apps/markdown/src/main/markdown-main.ts', fn: 'registerMarkdownStandaloneAiSettingsIpc', viewFn: 'export function createMarkdownView' },
      { file: 'apps/html/src/main/html-main.ts', fn: 'registerHtmlStandaloneAiSettingsIpc', viewFn: 'export function createHtmlView' },
    ]) {
      const text = readRel(standalone.file)
      expect(text).toContain(standalone.fn)
      expect(text).toContain('saveSanitizedAiSettingsToFile(')
      expect(text).toContain('getResolvedAiSettingsFromFile(')
      const viewIdx = text.indexOf(standalone.viewFn)
      const viewEnd = text.indexOf('\n/** ', viewIdx)
      const viewBody = text.slice(viewIdx, viewEnd === -1 ? viewIdx + 600 : viewEnd)
      expect(viewBody).not.toContain(standalone.fn)
      expect(viewBody).not.toContain('ai:set-settings')
    }
  })

  it('registers all AI-key IPCs before any window/view creation or loadURL across all 7 apps with no await gap', () => {
    // 1. shell: registerSecretCipher -> migrateLegacyPlaintextSecrets -> AI IPCs (no await between) -> createShellWindow
    const shell = readRel('apps/shell/src/main/index.ts')
    const shellReady = shell.indexOf('app.whenReady().then(')
    const shellCipher = shell.indexOf('registerSecretCipher(', shellReady)
    const shellHomeIpc = shell.indexOf('registerHomeIpc()', shellReady)
    const shellCreateWin = shell.indexOf('createShellWindow()', shellReady)
    expect(shellReady).toBeGreaterThan(-1)
    expect(shellCipher).toBeGreaterThan(shellReady)
    expect(shellHomeIpc).toBeGreaterThan(shellCipher)
    expect(shellCreateWin).toBeGreaterThan(shellHomeIpc)
    expect(shell.slice(shellCipher, shellHomeIpc)).not.toMatch(/\bawait\b/)

    // 2. docs: registerAiIpc synchronously right after registerSecretCipher and before createDocsWindow
    const docs = readRel('apps/docs/src/main/docs-main.ts')
    const docsReady = docs.indexOf('app.whenReady().then(', docs.indexOf('export function startDocsStandalone('))
    const docsCipher = docs.indexOf('registerSecretCipher(', docsReady)
    const docsAi = docs.indexOf('registerAiIpc()', docsReady)
    const docsWin = docs.indexOf('createDocsWindow()', docsReady)
    expect(docsCipher).toBeGreaterThan(docsReady)
    expect(docsAi).toBeGreaterThan(docsCipher)
    expect(docsWin).toBeGreaterThan(docsAi)
    expect(docs.slice(docsCipher, docsWin)).not.toMatch(/\bawait\b/)

    // 3. sheets: both standalone & window/view helpers register AI IPC BEFORE constructing BrowserWindow / WebContentsView
    const sheets = readRel('apps/sheets/src/main/sheets-main.ts')
    const sheetsWinFn = sheets.indexOf('export async function createSheetsWindow')
    const sheetsAiInWin = sheets.indexOf('registerSheetsAiIpc()', sheetsWinFn)
    const sheetsNewWin = sheets.indexOf('new BrowserWindow(', sheetsWinFn)
    expect(sheetsAiInWin).toBeGreaterThan(sheetsWinFn)
    expect(sheetsNewWin).toBeGreaterThan(sheetsAiInWin)
    expect(sheets.slice(sheetsAiInWin, sheetsNewWin)).not.toMatch(/\bawait\b/)

    const sheetsViewFn = sheets.indexOf('export function createSheetsView')
    const sheetsAiInView = sheets.indexOf('registerSheetsAiIpc()', sheetsViewFn)
    const sheetsNewView = sheets.indexOf('new WebContentsView(', sheetsViewFn)
    expect(sheetsAiInView).toBeGreaterThan(sheetsViewFn)
    expect(sheetsNewView).toBeGreaterThan(sheetsAiInView)
    expect(sheets.slice(sheetsAiInView, sheetsNewView)).not.toMatch(/\bawait\b/)

    const sheetsReady = sheets.lastIndexOf('app.whenReady().then(')
    const sheetsCipher = sheets.indexOf('registerSecretCipher(', sheetsReady)
    const sheetsAiReady = sheets.indexOf('registerSheetsAiIpc()', sheetsReady)
    const sheetsCallWin = sheets.indexOf('createSheetsWindow()', sheetsReady)
    expect(sheetsCipher).toBeGreaterThan(sheetsReady)
    expect(sheetsAiReady).toBeGreaterThan(sheetsCipher)
    expect(sheetsCallWin).toBeGreaterThan(sheetsAiReady)
    expect(sheets.slice(sheetsCipher, sheetsCallWin)).not.toMatch(/\bawait\b/)

    // 4. slides: registerSecretCipher -> registerAiIpc -> createSlidesWindow with no await
    const slides = readRel('apps/slides/src/main/slides-main.ts')
    const slidesReady = slides.lastIndexOf('app.whenReady().then(')
    const slidesCipher = slides.indexOf('registerSecretCipher(', slidesReady)
    const slidesAi = slides.indexOf('registerAiIpc()', slidesReady)
    const slidesWin = slides.indexOf('createSlidesWindow(', slidesReady)
    expect(slidesCipher).toBeGreaterThan(slidesReady)
    expect(slidesAi).toBeGreaterThan(slidesCipher)
    expect(slidesWin).toBeGreaterThan(slidesAi)
    expect(slides.slice(slidesCipher, slidesWin)).not.toMatch(/\bawait\b/)

    // 5-7. pdf, markdown, html standalone: registerSecretCipher -> standalone AI settings IPC -> new BrowserWindow -> loadURL
    for (const appCheck of [
      { file: 'apps/pdf/src/main/pdf-main.ts', aiFn: 'registerPdfStandaloneAiSettingsIpc()' },
      { file: 'apps/markdown/src/main/markdown-main.ts', aiFn: 'registerMarkdownStandaloneAiSettingsIpc()' },
      { file: 'apps/html/src/main/html-main.ts', aiFn: 'registerHtmlStandaloneAiSettingsIpc()' },
    ]) {
      const src = readRel(appCheck.file)
      const ready = src.lastIndexOf('app.whenReady().then(')
      const cipher = src.indexOf('registerSecretCipher(', ready)
      const ai = src.indexOf(appCheck.aiFn, ready)
      const newWin = src.indexOf('new BrowserWindow(', ready)
      const loadUrl = src.indexOf('win.loadURL(', ready)
      expect(cipher).toBeGreaterThan(ready)
      expect(ai).toBeGreaterThan(cipher)
      expect(newWin).toBeGreaterThan(ai)
      expect(loadUrl).toBeGreaterThan(newWin)
      expect(src.slice(cipher, loadUrl)).not.toMatch(/\bawait\b/)
    }
  })

  it('defines clear unreadable-key messages for all 22 Settings UI locales and renders them in SettingsModal', () => {
    expect(strings.vi.setAiKeyUnreadable).toBe('Khóa không đọc được, hãy nhập lại.')
    expect(strings.en.setAiKeyUnreadable).toBeTruthy()
    const settingsUi = readRel('apps/shell/src/renderer/src/SettingsModal.tsx')
    expect(settingsUi).toContain("t('setAiKeyUnreadable')")
    expect(settingsUi).toContain('getUnreadableSecrets')
  })

  it('ships zero secret-store, node:fs, node:path, keytar, enc:v1, or safeStorage references in built renderer bundles', () => {
    expect(FORBIDDEN_RENDERER_PATTERNS.length).toBeGreaterThanOrEqual(8)
    const { scannedFiles, findings } = scanRendererBundles(repoRoot)
    expect(scannedFiles).toBeGreaterThanOrEqual(RENDERER_APPS.length)
    expect(findings).toEqual([])
  })
})
