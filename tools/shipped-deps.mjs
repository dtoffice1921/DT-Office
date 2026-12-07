import { readFileSync, existsSync, readdirSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { builtinModules, createRequire } from 'node:module'

const require = createRequire(import.meta.url)

export const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
const BUILTIN = new Set(builtinModules)

export const SRC_GLOBS = [
  'apps/docs/src',
  'apps/html/src',
  'apps/markdown/src',
  'apps/pdf/src',
  'apps/sheets/src',
  'apps/shell/src',
  'apps/slides/src',
  ...readdirSync(join(ROOT, 'packages'), { withFileTypes: true })
    .filter((e) => e.isDirectory())
    .map((e) => `packages/${e.name}/src`),
]
const CODE_EXT = /\.(ts|tsx|js|jsx|mjs|cjs)$/
const SKIP_DIR = /^(node_modules|out|dist|release|tests|__tests__|target)$/
const IMPLICIT = ['electron']
const SPECIFIERS = [
  /(?:^|[\n;])\s*(?:import|export)\b[^\n;]*?\bfrom\s*['"]([^'"\n]+)['"]/g,
  /\}\s*from\s*['"]([^'"\n]+)['"]/g,
  /(?:^|[\n;])\s*import\s*['"]([^'"\n]+)['"]/g,
  /(?<![.\w])(?:import|require)\s*\(\s*['"]([^'"\n]+)['"]/g,
]
const IN_NODE_MODULES = /node_modules\/((?:@[^/]+\/)?[^/?]+)/
const NPM_NAME = /^(@[a-z0-9-~][a-z0-9-._~]*\/)?[a-z0-9-~][a-z0-9-._~]*$/

const WORKSPACE_MODULES = SRC_GLOBS.map((g) => join(ROOT, g.replace(/\/src$/, ''), 'node_modules'))

function extraResourceSeeds() {
  const build = require(join(ROOT, 'apps/shell/electron-builder.cjs'))
  const entries = [build.extraResources, build.mac?.extraResources, build.win?.extraResources]
  const names = []
  for (const e of entries.flat()) {
    const viaNodeModules = e?.from && /node_modules\/((?:@[^/]+\/)?[^/]+)$/.exec(e.from)
    if (viaNodeModules) names.push(viaNodeModules[1])
    const viaSubpath = e?.from && /node_modules\/((?:@[^/]+\/)?[^/]+)\//.exec(e.from)
    if (viaSubpath) names.push(viaSubpath[1])
  }
  return names
}

function bareName(spec) {
  if (!spec || spec.startsWith('node:')) return null
  const viaPath = IN_NODE_MODULES.exec(spec)
  if (viaPath) return viaPath[1]
  if (spec.startsWith('.') || spec.startsWith('/')) return null
  const parts = spec.split('/')
  const name = spec.startsWith('@') ? parts.slice(0, 2).join('/') : parts[0]
  if (BUILTIN.has(name) || name.startsWith('@dtoffice/')) return null
  return NPM_NAME.test(name) ? name : null
}

function walk(dir, out = []) {
  if (!existsSync(dir)) return out
  for (const e of readdirSync(dir, { withFileTypes: true })) {
    if (e.isDirectory()) {
      if (!SKIP_DIR.test(e.name)) walk(join(dir, e.name), out)
    } else if (CODE_EXT.test(e.name)) out.push(join(dir, e.name))
  }
  return out
}

export function importedNames() {
  const names = new Set([...IMPLICIT, ...extraResourceSeeds()])
  for (const g of SRC_GLOBS) {
    for (const file of walk(join(ROOT, g))) {
      const text = readFileSync(file, 'utf8')
      for (const re of SPECIFIERS) {
        for (const m of text.matchAll(re)) {
          const n = bareName(m[1])
          if (n) names.add(n)
        }
      }
    }
  }
  return names
}

function topLevelPackages() {
  const dirs = (at) => readdirSync(at, { withFileTypes: true }).filter((e) => e.isDirectory())
  const top = dirs(join(ROOT, 'node_modules')).map((e) => e.name)
  const scoped = top.filter((n) => n.startsWith('@'))
  return [
    ...top.filter((n) => !n.startsWith('@')),
    ...scoped.flatMap((s) => dirs(join(ROOT, 'node_modules', s)).map((e) => `${s}/${e.name}`)),
  ]
}

function pkgDir(name) {
  const root = join(ROOT, 'node_modules', name)
  if (existsSync(join(root, 'package.json'))) return root
  for (const owner of topLevelPackages()) {
    const nested = join(ROOT, 'node_modules', owner, 'node_modules', name)
    if (existsSync(join(nested, 'package.json'))) return nested
  }
  for (const modules of WORKSPACE_MODULES) {
    const own = join(modules, name)
    if (existsSync(join(own, 'package.json'))) return own
  }
  return null
}

const manifest = (dir) => JSON.parse(readFileSync(join(dir, 'package.json'), 'utf8'))

/** Transitive closure over runtime deps of shipped packages (includes dev-declared runtime bundles). */
export function collectShippedClosure(seed = importedNames()) {
  const seen = new Map()
  const queue = [...seed].map((name) => ({ name, optional: false }))
  const missing = new Set()
  while (queue.length > 0) {
    const { name, optional } = queue.shift()
    if (seen.has(name)) continue
    const dir = pkgDir(name)
    if (dir === null) {
      if (!optional) missing.add(name)
      seen.set(name, null)
      continue
    }
    const pkg = manifest(dir)
    seen.set(name, { dir, pkg })
    for (const dep of Object.keys(pkg.dependencies ?? {})) {
      if (!seen.has(dep)) queue.push({ name: dep, optional: false })
    }
    for (const dep of Object.keys(pkg.optionalDependencies ?? {})) {
      if (!seen.has(dep)) queue.push({ name: dep, optional: true })
    }
  }
  return { resolved: [...seen].filter(([, v]) => v !== null), missing }
}
