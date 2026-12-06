import { test, expect } from '@playwright/test'
import {
  launchShell,
  closeAndSaveVideo,
  waitForPageWithUrl,
  freeMcpPort,
  connectMcpSession,
} from './helpers'
import { existsSync } from 'node:fs'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

/**
 * MCP visible-editing path, end to end against the real built app.
 *
 * Pre-seeds the MCP settings, launches the shell, then drives the local MCP
 * server over Streamable HTTP exactly as an external agent would:
 * create_session family=docx (opens a visible tab) → insert_content → apply_ops (format)
 * → save_session (writes the file). Asserts both the on-disk docx and that a
 * docs tab actually appeared in the shell UI.
 */

test.describe('MCP visible document session', () => {
  test('creates, formats and saves a docx through a visible tab', async () => {
    const port = await freeMcpPort()
    const outDir = await mkdtemp(join(tmpdir(), 'genoffice-mcp-e2e-'))
    const outFile = join(outDir, 'mcp-visible.docx')
    // seed an app-settings.json that both skips onboarding and turns MCP on;
    // launchShell only writes its own file when onboardingSeen is requested,
    // so seed it here and leave that option off.
    const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-mcp-userdata-'))
    await writeFile(
      join(userDataDir, 'app-settings.json'),
      JSON.stringify({ onboardingSeen: true, mcpEnabled: true, mcpPort: port }),
    )
    const launched = await launchShell({
      videoDir: 'mcp-visible',
      userDataDir,
    })
    const { app, page } = launched
    try {
      const call = await connectMcpSession(port, userDataDir)

      // 1. open a visible blank document
      const created = await call('create_session', { family: 'docx' })
      expect(created.isError).toBeFalsy()

      // the shell UI shows a real docs tab (the visible half of the feature)
      const editorTab = page.locator('.tab-bar .tab-item:not(.tab-home)')
      await expect(editorTab).toHaveCount(1)
      const editorPage = await waitForPageWithUrl(app, 'genoffice-app://docs')

      // 2. write content (visible edit), 3. format it
      const inserted = await call('insert_content', {
        html: '<h1>Quarterly Report</h1><p>Revenue grew steadily.</p><ul><li>North</li><li>South</li></ul>',
      })
      expect(inserted.isError, inserted.text).toBeFalsy()

      const formatted = await call('apply_ops', {
        ops: [
          { op: 'setParagraphFormat', target: { blockIndexes: [0] }, align: 'center' },
          { op: 'setFont', target: { blockIndexes: [1] }, bold: true },
        ],
      })
      expect(formatted.isError, formatted.text).toBeFalsy()

      // the live editor really shows the content
      await expect(editorPage.locator('.ProseMirror')).toContainText('Quarterly Report')

      // 4. output to an explicit path
      const saved = await call('save_session', { path: outFile })
      expect(saved.isError, saved.text).toBeFalsy()
      expect(existsSync(outFile)).toBe(true)

      const bytes = await readFile(outFile)
      expect(bytes.byteLength).toBeGreaterThan(0)
      // docx is a zip whose entries start with PK
      expect(bytes[0]).toBe(0x50)
      expect(bytes[1]).toBe(0x4b)

      // the renderer's direct save IPC only accepts targets the MCP layer resolved
      const stray = join(outDir, 'stray.docx')
      const refused = await editorPage.evaluate(
        (target) =>
          (
            window as unknown as {
              desktop: {
                saveDocxTo: (
                  p: string,
                  d: ArrayBuffer,
                  o: boolean,
                ) => Promise<{ ok: boolean; error?: string }>
              }
            }
          ).desktop.saveDocxTo(target, new ArrayBuffer(4), true),
        stray,
      )
      expect(refused.ok).toBe(false)
      expect(refused.error).toContain('not authorized')
      expect(existsSync(stray)).toBe(false)

      // read it back through the file tool to confirm the content persisted
      const readBack = await call('read_docx', { path: outFile })
      expect(readBack.isError).toBeFalsy()
      expect(readBack.text).toContain('Quarterly Report')
      expect(readBack.text).toContain('Revenue grew steadily')
    } finally {
      await closeAndSaveVideo(launched, 'mcp-visible')
    }
  })
})
