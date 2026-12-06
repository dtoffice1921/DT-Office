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
import JSZip from 'jszip'

/**
 * MCP visible deck session, end to end against the real built app.
 *
 * create_session family=pptx (opens a visible slides tab) → apply_slide_ops (title + bullets,
 * seen live by the user) → read_deck (element ids) → save_session (writes the
 * file). Asserts the on-disk pptx content and that a slides tab actually
 * appeared in the shell UI.
 */

test.describe('MCP visible deck session', () => {
  test('creates, edits and saves a pptx through a visible slides tab', async () => {
    const port = await freeMcpPort()
    const outDir = await mkdtemp(join(tmpdir(), 'genoffice-mcp-deck-'))
    const outFile = join(outDir, 'mcp-deck.pptx')
    const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-mcp-deck-userdata-'))
    await writeFile(
      join(userDataDir, 'app-settings.json'),
      JSON.stringify({ onboardingSeen: true, mcpEnabled: true, mcpPort: port }),
    )
    const launched = await launchShell({
      videoDir: 'mcp-visible-deck',
      userDataDir,
    })
    const { app, page } = launched
    try {
      const call = await connectMcpSession(port, userDataDir)

      // 1. open a visible blank deck — the session tools do not need the
      // background switch, so they are registered with the default settings
      const created = await call('create_session', { family: 'pptx' })
      expect(created.isError, created.text).toBeFalsy()

      // the shell UI shows a real slides tab (the visible half of the feature)
      const editorTab = page.locator('.tab-bar .tab-item:not(.tab-home)')
      await expect(editorTab).toHaveCount(1)
      const editorPage = await waitForPageWithUrl(app, 'genoffice-app://slides')

      // the visible tab really renders the deck (slide canvas mounted, blank
      // slide painted). Snapshot every painted canvas: MCP edits live in the
      // main-process session with no originating renderer, so the tab only
      // hears about them via the bridge's deck-changed push — the canvases
      // must actually change once the op below lands.
      await expect(editorPage.locator('canvas').first()).toBeVisible({ timeout: 15_000 })
      const canvasFingerprints = () =>
        editorPage.evaluate(() =>
          Array.from(document.querySelectorAll('canvas'), (el) => {
            try {
              return (el as HTMLCanvasElement).toDataURL()
            } catch {
              return ''
            }
          }),
        )
      await editorPage.waitForTimeout(300) // let the initial blank paint settle
      const beforePaint = await canvasFingerprints()
      expect(beforePaint.length).toBeGreaterThan(0)

      // 2. build slide 1 with one atomic transaction
      const EMU = 9525
      const applied = await call('apply_slide_ops', {
        ops: [
          {
            op: 'addElement',
            target: { slide: 0 },
            kind: 'textbox',
            offset: { x: EMU, y: 2 * EMU, cx: 30 * EMU, cy: 3 * EMU },
            paragraphs: [{ runs: [{ text: 'Deck From MCP', bold: true, fontSize: 32 }] }],
          },
        ],
      })
      expect(applied.isError, applied.text).toBeFalsy()
      expect(applied.text).toContain('"applied": true')
      // the render tree (base64 image data) must not come back in the tool
      // result: only the canvas push needs it
      expect(applied.text).not.toContain('"slides"')

      // …and the canvas actually repaints with it (this is the "watch the deck
      // build live" half of the feature; a swallowed broadcast leaves it blank)
      await expect
        .poll(
          async () => {
            const after = await canvasFingerprints()
            return after.some((fp, i) => fp !== '' && fp !== beforePaint[i])
          },
          { timeout: 15_000 },
        )
        .toBe(true)

      // 3. read the deck back: the element exists with a durable id
      const read = await call('read_deck', {})
      expect(read.isError, read.text).toBeFalsy()
      expect(read.text).toContain('Deck From MCP')

      // 4. output to an explicit path (ends the session)
      const saved = await call('save_session', { path: outFile })
      expect(saved.isError, saved.text).toBeFalsy()
      expect(existsSync(outFile)).toBe(true)

      // a second edit after the save reports the closed session
      const afterSave = await call('apply_slide_ops', {
        ops: [{ op: 'deleteSlide', target: { slide: 0 } }],
      })
      expect(afterSave.isError).toBe(true)

      // unpack the saved pptx and assert the content landed
      const zip = await JSZip.loadAsync(await readFile(outFile))
      const slideXml = await zip.file('ppt/slides/slide1.xml')!.async('string')
      expect(slideXml).toContain('Deck From MCP')
    } finally {
      await closeAndSaveVideo(launched, 'mcp-visible-deck')
    }
  })
})
