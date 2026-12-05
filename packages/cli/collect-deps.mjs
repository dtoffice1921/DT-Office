// Copies the runtime dependencies the bundle leaves external (jsdom and its
// tree) into dist/node_modules, mirroring their layout under the checkout's
// node_modules so nested versions keep resolving. The packaged app ships the
// result beside genoffice.cjs (Resources/cli/node_modules); src/dom.ts resolves
// jsdom from there.
import { cpSync, existsSync, mkdirSync, readFileSync, rmSync } from 'node:fs'
import { basename, dirname, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const PRUNE_DIRS = new Set([
  'node_modules',
  'test',
  'tests',
  '__tests__',
  'example',
  'examples',
  'doc',
  'docs',
  '.github',
])

const KEEP_NOTICE_RE = /^(?:licen[cs]e|notice|copying)(?:\.|$)/i
const DOC_FILE_RE =
  /\.(?:md|markdown)$|^(?:readme|changelog|changes|history|authors|contributors|security|funding)(?:\.(?:md|markdown|txt|rst))?$/i

/**
 * Filter non-runtime files (sourcemaps, TS declarations, docs, tests) when copying
 * external runtime packages into `Resources/cli/node_modules`, preserving all
 * JS/WASM/JSON/CSS runtime assets and LICENSE/NOTICE files.
 */
export function shouldCopyRuntimeDepEntry(relPath) {
  if (!relPath || relPath === '.') return true
  const parts = relPath.split(/[\\/]/).filter(Boolean)
  for (const part of parts.slice(0, -1)) {
    if (PRUNE_DIRS.has(part)) return false
  }
  const leaf = basename(parts[parts.length - 1] ?? '')
  if (!leaf) return true
  if (PRUNE_DIRS.has(leaf)) return false
  if (KEEP_NOTICE_RE.test(leaf)) return true
  if (/\.(?:map|d\.ts|d\.mts|d\.cts)$/i.test(leaf)) return false
  if (/\.(?:test|spec)\.[^.]+$/i.test(leaf)) return false
  if (DOC_FILE_RE.test(leaf)) return false
  return true
}

export function collectRuntimeDeps(here = dirname(fileURLToPath(import.meta.url))) {
  const rootModules = resolve(here, '../../node_modules')
  const out = join(here, 'dist', 'node_modules')
  const EXTERNALS = ['jsdom', '@rhwp/core']

  function resolvePkg(name, from) {
    let dir = from
    for (;;) {
      const candidate = join(dir, 'node_modules', name)
      if (existsSync(join(candidate, 'package.json'))) return candidate
      const parent = dirname(dir)
      if (parent === dir) return null
      dir = parent
    }
  }

  const seen = new Set()
  function walk(name, from) {
    const dir = resolvePkg(name, from)
    if (!dir) throw new Error(`genoffice deps: cannot resolve ${name} from ${from}`)
    if (seen.has(dir)) return
    seen.add(dir)
    const pkg = JSON.parse(readFileSync(join(dir, 'package.json'), 'utf8'))
    for (const dep of Object.keys(pkg.dependencies ?? {})) walk(dep, dir)
    for (const dep of Object.keys(pkg.optionalDependencies ?? {})) {
      if (resolvePkg(dep, dir)) walk(dep, dir)
    }
  }
  for (const name of EXTERNALS) walk(name, resolve(here, '..', '..'))

  rmSync(out, { recursive: true, force: true })
  mkdirSync(out, { recursive: true })
  for (const dir of seen) {
    const rel = relative(rootModules, dir)
    if (rel.startsWith('..'))
      throw new Error(`genoffice deps: ${dir} is outside the root node_modules`)
    cpSync(dir, join(out, rel), {
      recursive: true,
      dereference: true,
      filter: (src) => {
        const relPath = relative(dir, src)
        // Allow copying nested node_modules/pkg root itself only at relPath=''
        if (relPath && relPath.split(sep).includes('node_modules')) return false
        return shouldCopyRuntimeDepEntry(relPath)
      },
    })
  }
  console.log(`genoffice deps: ${seen.size} packages → ${relative(here, out)}`)
  return { count: seen.size, outDir: out }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  collectRuntimeDeps()
}
