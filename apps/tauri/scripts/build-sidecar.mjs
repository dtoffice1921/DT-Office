// Bundles the Node sidecar (sidecar/main.ts, with the Sheets, Slides and PDF
// main-process modules) into one CommonJS file run by the bundled Node:
//   src-tauri/node-resources/sidecar/office-sidecar.cjs
// `electron` resolves to sidecar/electron.ts. Vite-style `?raw` imports become
// strings and `?asset` imports are copied beside the bundle (sidecar/assets).
import { build } from 'esbuild'
import { copyFileSync, mkdirSync, rmSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const tauriRoot = resolve(here, '..')
const outDir = join(tauriRoot, 'src-tauri/node-resources/sidecar')
const outFile = join(outDir, 'office-sidecar.cjs')

const rawText = {
  name: 'raw-text',
  setup(b) {
    b.onResolve({ filter: /\?raw$/ }, (args) => ({
      path: resolve(args.resolveDir, args.path.replace(/\?raw$/, '')),
      namespace: 'raw-text',
    }))
    b.onLoad({ filter: /.*/, namespace: 'raw-text' }, async (args) => ({
      contents: await readFile(args.path, 'utf8'),
      loader: 'text',
    }))
  },
}

/** `?asset`: copy the file into sidecar/assets and export its runtime path. */
const assets = {
  name: 'asset-path',
  setup(b) {
    b.onResolve({ filter: /\?asset$/ }, async (args) => {
      const request = args.path.replace(/\?asset$/, '')
      const resolved = await b.resolve(request, { resolveDir: args.resolveDir, kind: args.kind })
      if (resolved.errors.length) return { errors: resolved.errors }
      return { path: resolved.path, namespace: 'asset-path' }
    })
    b.onLoad({ filter: /.*/, namespace: 'asset-path' }, (args) => {
      const name = basename(args.path)
      mkdirSync(join(outDir, 'assets'), { recursive: true })
      copyFileSync(args.path, join(outDir, 'assets', name))
      return {
        contents: `module.exports = require('node:path').join(__dirname, 'assets', ${JSON.stringify(name)})`,
        loader: 'js',
      }
    })
  },
}

rmSync(outDir, { recursive: true, force: true })
mkdirSync(outDir, { recursive: true })

await build({
  entryPoints: [join(tauriRoot, 'sidecar/main.ts')],
  outfile: outFile,
  bundle: true,
  platform: 'node',
  target: 'node22',
  format: 'cjs',
  logLevel: 'info',
  alias: { electron: join(tauriRoot, 'sidecar/electron.ts') },
  define: { 'import.meta.url': '__sidecarImportMetaUrl' },
  banner: {
    js: "const __sidecarImportMetaUrl = require('node:url').pathToFileURL(__filename).href;",
  },
  jsx: 'automatic',
  // jsdom reads its stylesheet from disk: the CLI ships it in cli/node_modules,
  // which the sidecar resolves through NODE_PATH (src-tauri/src/sidecar.rs)
  external: ['jsdom', 'mermaid', '@rhwp/core', '*.node'],
  loader: {
    '.css': 'empty',
    '.ttf': 'empty',
    '.woff': 'empty',
    '.woff2': 'empty',
    '.svg': 'empty',
    '.png': 'empty',
  },
  plugins: [rawText, assets],
})
