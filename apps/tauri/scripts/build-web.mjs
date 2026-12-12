// Build the web half of the Tauri app into apps/tauri/dist:
//   dist/markdown/  apps/markdown renderer + its preload, rebuilt on the shim
//   dist/html/      apps/html renderer + its preload, rebuilt on the shim
//   dist/docs/      apps/docs (Word) renderer + its preload, rebuilt on the shim
//   dist/launcher/  the start window (new / open)
//   dist/ai-settings/ the AI model settings window (shell's settings pane)
//   dist/probe/     layout-probe.js, the layout probe as an IIFE for the
//                   Electron comparison run (tools/tauri/probe-electron.mjs)
//
// Each editor build starts from that app's own vite.renderer.config.ts, so its
// plugins and dedupe rules stay the single source of truth; only output, base,
// the `electron` alias and the entry prelude are added here.
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { build, loadConfigFromFile, mergeConfig } from 'vite'

const here = dirname(fileURLToPath(import.meta.url))
const tauriRoot = resolve(here, '..')
const appsRoot = resolve(tauriRoot, '..')
const outRoot = join(tauriRoot, 'dist')
const compat = join(tauriRoot, 'src/compat')
const packagesRoot = resolve(appsRoot, '../packages')

/** Same source aliases as apps/docs/electron.vite.config.ts (workspace TS, not a stale copy). */
const docxEngineAlias = [
  {
    find: /^@genoffice\/docx-engine\/lazy-media$/,
    replacement: join(packagesRoot, 'docx-engine/src/lazy-media.ts'),
  },
  {
    find: /^@genoffice\/docx-engine\/zip-splice$/,
    replacement: join(packagesRoot, 'docx-engine/src/zip-splice.ts'),
  },
  {
    find: /^@genoffice\/docx-engine$/,
    replacement: join(packagesRoot, 'docx-engine/src/index.ts'),
  },
]

/** Tauri IPC on macOS goes through the ipc: scheme (http://ipc.localhost elsewhere). */
const TAURI_CONNECT_SOURCES = 'ipc: http://ipc.localhost'

/** Add the Tauri IPC origins to the page's own CSP meta tag. */
export function patchCsp(html) {
  return html.replace(/connect-src ([^;"]*)/, (match, sources) =>
    sources.includes('ipc:') ? match : `connect-src ${sources} ${TAURI_CONNECT_SOURCES}`,
  )
}

/** Run the compat layer and the app's own preload before its renderer entry. */
function preludePlugin(app) {
  const entry = join(appsRoot, app, 'src/renderer/main.tsx')
  const preload = join(appsRoot, app, 'src/preload/index.ts')
  return {
    name: 'dto-tauri-prelude',
    enforce: 'pre',
    transform(code, id) {
      if (id !== entry) return null
      const prelude = [
        `import ${JSON.stringify(join(compat, 'report-ready.ts'))};`,
        ...(app === 'markdown'
          ? [`import ${JSON.stringify(join(compat, 'markdown-prelude.ts'))};`]
          : []),
        `import ${JSON.stringify(preload)};`,
        ...(app === 'docs'
          ? [`import ${JSON.stringify(join(tauriRoot, 'src/probe/probe-tauri.ts'))};`]
          : []),
      ].join('\n')
      return { code: `${prelude}\n${code}`, map: null }
    },
    transformIndexHtml(html) {
      return patchCsp(html)
    },
  }
}

async function buildEditor(app) {
  const appDir = join(appsRoot, app)
  const loaded = await loadConfigFromFile(
    { command: 'build', mode: 'production' },
    join(appDir, 'vite.renderer.config.ts'),
    appDir,
  )
  const config = mergeConfig(loaded?.config ?? {}, {
    configFile: false,
    root: join(appDir, 'src/renderer'),
    base: './',
    logLevel: 'warn',
    plugins: [preludePlugin(app)],
    resolve: {
      alias: [
        { find: /^electron$/, replacement: join(compat, 'electron-shim.ts') },
        ...(app === 'docs' ? docxEngineAlias : []),
      ],
    },
    build: {
      outDir: join(outRoot, app),
      emptyOutDir: true,
      // WebKit on macOS 11+ (Safari 14 engine) is the floor this build targets
      target: ['safari14', 'es2021'],
      chunkSizeWarningLimit: 8000,
      reportCompressedSize: false,
    },
  })
  await build(config)
}

async function buildLauncher() {
  await build({
    configFile: false,
    root: join(tauriRoot, 'src/launcher'),
    base: './',
    logLevel: 'warn',
    build: {
      outDir: join(outRoot, 'launcher'),
      emptyOutDir: true,
      target: ['safari14', 'es2021'],
      reportCompressedSize: false,
    },
  })
}

/** The AI model settings window (phase 5): the shell's settings pane, standalone. */
async function buildAiSettings() {
  const shellDir = join(appsRoot, 'shell')
  const loaded = await loadConfigFromFile(
    { command: 'build', mode: 'production' },
    join(shellDir, 'electron.vite.config.ts'),
    shellDir,
  )
  const react = (loaded?.config?.renderer?.plugins ?? []).flat()
  await build({
    configFile: false,
    root: join(tauriRoot, 'src/ai-settings'),
    base: './',
    logLevel: 'warn',
    plugins: react,
    resolve: {
      alias: [{ find: /^electron$/, replacement: join(compat, 'electron-shim.ts') }],
    },
    build: {
      outDir: join(outRoot, 'ai-settings'),
      emptyOutDir: true,
      target: ['safari14', 'es2021'],
      chunkSizeWarningLimit: 8000,
      reportCompressedSize: false,
    },
  })
}

async function buildProbe() {
  await build({
    configFile: false,
    logLevel: 'warn',
    build: {
      outDir: join(outRoot, 'probe'),
      emptyOutDir: true,
      // runs in Electron's Chromium and in WebKit alike
      target: ['safari14', 'es2021'],
      minify: false,
      reportCompressedSize: false,
      lib: {
        entry: join(tauriRoot, 'src/probe/probe-iife.ts'),
        formats: ['iife'],
        name: 'dtoLayoutProbe',
        fileName: () => 'layout-probe.js',
      },
    },
  })
}

const isMain = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)
if (isMain) {
  const only = process.argv.slice(2)
  const targets = only.length
    ? only
    : ['launcher', 'markdown', 'html', 'docs', 'sheets', 'slides', 'pdf', 'ai-settings', 'probe']
  for (const target of targets) {
    const started = Date.now()
    if (target === 'launcher') await buildLauncher()
    else if (target === 'probe') await buildProbe()
    else if (target === 'ai-settings') await buildAiSettings()
    else await buildEditor(target)
    console.log(`[build-web] ${target} built in ${((Date.now() - started) / 1000).toFixed(1)}s`)
  }
}
