// Build the web half of the Tauri app into apps/tauri/dist:
//   dist/markdown/  apps/markdown renderer + its preload, rebuilt on the shim
//   dist/html/      apps/html renderer + its preload, rebuilt on the shim
//   dist/launcher/  the start window (new / open)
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
      alias: [{ find: /^electron$/, replacement: join(compat, 'electron-shim.ts') }],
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

const isMain = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)
if (isMain) {
  const only = process.argv.slice(2)
  const targets = only.length ? only : ['launcher', 'markdown', 'html']
  for (const target of targets) {
    const started = Date.now()
    if (target === 'launcher') await buildLauncher()
    else await buildEditor(target)
    console.log(`[build-web] ${target} built in ${((Date.now() - started) / 1000).toFixed(1)}s`)
  }
}
