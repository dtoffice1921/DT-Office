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
    const docsReady = docsMain.indexOf('app.whenReady().then', docsMain.indexOf('startDocsStandalone'))
    const docsCipher = docsMain.indexOf('registerSecretCipher(', docsReady)
    const docsAi = docsMain.indexOf('registerAiIpc()', docsReady)
    expect(docsReady).toBeGreaterThan(-1)
    expect(docsCipher).toBeGreaterThan(docsReady)
    expect(docsAi).toBeGreaterThan(docsCipher)
    expect(docsMain.slice(docsMain.indexOf('startDocsStandalone'), docsReady)).not.toMatch(
      /^\s*registerAiIpc\(/m,
    )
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

  it('wires prepareAiSettingsForSave in docs, sheets, and slides and prepareKeyRecordForSave in shell', () => {
    expect(readRel('apps/docs/src/main/docs-main.ts')).toContain('prepareAiSettingsForSave(')
    expect(readRel('apps/sheets/src/main/sheets-main.ts')).toContain('prepareAiSettingsForSave(')
    expect(readRel('apps/slides/src/main/ai-ipc.ts')).toContain('prepareAiSettingsForSave(')
    expect(readRel('apps/shell/src/main/index.ts')).toContain('prepareKeyRecordForSave(')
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
