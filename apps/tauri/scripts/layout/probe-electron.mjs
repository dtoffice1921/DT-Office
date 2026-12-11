// Measure every layout target in the Electron build (Chromium), from source:
// the same renderer code as the Tauri build of this branch.
//
//   npm run build -w @genoffice/docs && npm run build -w @genoffice/shell
//   node probe-electron.mjs --out electron.json [--only ids]
//
// Launches apps/shell (as e2e/helpers.ts does) once per document, opens the
// Word editor's page, injects the layout probe (apps/tauri/dist/probe, built by
// `build-web.mjs probe`) and runs it with the truth cases.
/* global window, location -- page.evaluate callbacks run in the editor page */
import { createRequire } from 'node:module'
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { layoutTargets, option, repoRoot } from './targets.mjs'

const require = createRequire(import.meta.url)
const { _electron: electron } = require('playwright-core')

const out = option('out', 'electron.json')
const SHELL_DIR = join(repoRoot, 'apps/shell')
const PROBE = join(repoRoot, 'apps/tauri/dist/probe/layout-probe.js')
for (const needed of [join(SHELL_DIR, 'out/main/index.js'), PROBE]) {
  if (!existsSync(needed)) {
    console.error(`missing ${needed}: build the shell, the docs app and the probe first`)
    process.exit(2)
  }
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms))

async function docsPage(app, timeoutMs = 60_000) {
  const deadline = Date.now() + timeoutMs
  for (;;) {
    for (const page of app.windows()) {
      const href = page.url() || (await page.evaluate(() => location.href).catch(() => ''))
      if (href.includes('://docs/')) return page
    }
    if (Date.now() > deadline) throw new Error('no Word editor page opened')
    await app.waitForEvent('window', { timeout: 1_000 }).catch(() => {})
  }
}

async function run(target) {
  const userData = mkdtempSync(join(tmpdir(), 'dto-electron-'))
  writeFileSync(join(userData, 'app-settings.json'), JSON.stringify({ onboardingSeen: true }))
  const { ELECTRON_RUN_AS_NODE: _drop, ...hostEnv } = process.env
  const args = process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []
  const started = Date.now()
  let app
  try {
    app = await electron.launch({
      executablePath: createRequire(join(SHELL_DIR, 'package.json'))('electron'),
      args: [...args, SHELL_DIR, target.docx],
      env: {
        ...hostEnv,
        GENOFFICE_USER_DATA: userData,
        GENOFFICE_NO_SPARE_VIEW: '1',
        GENOFFICE_SKIP_EXTERNAL_CACHE: '1',
        GENOFFICE_LANG: 'en',
        ...(process.platform === 'linux' ? { ELECTRON_DISABLE_SANDBOX: '1' } : {}),
      },
      timeout: 60_000,
    })
    const page = await docsPage(app)
    // same window as the Word truths spec: width-fit lands at 100%
    await app.evaluate(({ BrowserWindow }) => {
      BrowserWindow.getAllWindows()[0]?.setBounds({ x: 0, y: 0, width: 1360, height: 1500 })
    })
    await sleep(500)
    // the editor's CSP refuses inline scripts; evaluating over the DevTools
    // protocol is not subject to it
    await page.evaluate(readFileSync(PROBE, 'utf8'))
    const result = await page.evaluate(
      ([cases]) => window.__dtoLayoutProbe(cases, 'chromium'),
      [target.cases ?? []],
    )
    return { ...result, wallMs: Date.now() - started }
  } catch (error) {
    return { error: String(error?.message ?? error).slice(0, 500), wallMs: Date.now() - started }
  } finally {
    await app?.close().catch(() => {})
    rmSync(userData, { recursive: true, force: true })
  }
}

const results = {}
const targets = layoutTargets({ only: option('only') })
for (const [i, target] of targets.entries()) {
  const result = await run(target)
  results[target.id] = result
  console.log(
    `[${i + 1}/${targets.length}] ${target.id}: ${result.error ? `ERROR ${result.error}` : `${result.pages} pages`} (${result.wallMs} ms)`,
  )
  writeFileSync(out, JSON.stringify({ engine: 'electron-chromium', results }, null, 1))
}
