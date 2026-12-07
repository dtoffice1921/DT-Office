/**
 * Dependency license gate: every production AND shipped-bundle runtime npm dependency
 * must carry a license from the permissive allowlist, so a copyleft dependency
 * cannot slip into a release even when declared under workspace devDependencies.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { ROOT, collectShippedClosure } from './shipped-deps.mjs'

const ALLOWED = new Set([
  'MIT',
  'MIT-0',
  'Apache-2.0',
  'ISC',
  'BSD-2-Clause',
  'BSD-3-Clause',
  '0BSD',
  'BlueOak-1.0.0',
  'CC0-1.0',
  'CC-BY-4.0',
  'Zlib',
  'Unlicense',
  'Python-2.0',
  'Unicode-3.0',
  'OFL-1.1',
])

/** Packages whose published package.json lacks a license field; license
 * verified manually against the LICENSE file shipped in the package. */
const EXCEPTIONS = {
  '@univerjs/telemetry': 'Apache-2.0',
  // mermaid dependency; ships an MIT `license` file but no package.json field
  khroma: 'MIT',
  // package.json & LICENSE.txt declare MIT; missing license field in package-lock.json
  mathlive: 'MIT',
}

/** Minimal SPDX expression check: OR passes if any branch is allowed,
 * AND requires every branch, WITH falls back to the base license. */
function isAllowed(expr) {
  let s = expr.trim()
  while (s.startsWith('(') && s.endsWith(')')) {
    const inner = s.slice(1, -1)
    let depth = 0
    let balanced = true
    for (const ch of inner) {
      if (ch === '(') depth++
      else if (ch === ')') depth--
      if (depth < 0) balanced = false
    }
    if (!balanced || depth !== 0) break
    s = inner.trim()
  }
  const splitTop = (sep) => {
    const parts = []
    let depth = 0
    let start = 0
    for (let i = 0; i <= s.length - sep.length; i++) {
      if (s[i] === '(') depth++
      else if (s[i] === ')') depth--
      else if (depth === 0 && s.startsWith(sep, i)) {
        parts.push(s.slice(start, i))
        start = i + sep.length
        i += sep.length - 1
      }
    }
    parts.push(s.slice(start))
    return parts
  }
  const orParts = splitTop(' OR ')
  if (orParts.length > 1) return orParts.some(isAllowed)
  const andParts = splitTop(' AND ')
  if (andParts.length > 1) return andParts.every(isAllowed)
  // legacy "A/B" dual-license shorthand
  const slashParts = s.includes('/') ? s.split('/') : [s]
  if (slashParts.length > 1) return slashParts.some(isAllowed)
  const withParts = s.split(' WITH ')
  return ALLOWED.has(withParts[0].trim())
}

const lock = JSON.parse(readFileSync(join(ROOT, 'package-lock.json'), 'utf8'))
const violations = []
const checked = new Set()

function checkEntry(name, rawLicense, sourceLabel) {
  const key = `${name}:${rawLicense ?? ''}`
  if (checked.has(key)) return
  checked.add(key)
  const license = rawLicense || EXCEPTIONS[name]
  if (!license) {
    violations.push(
      `${name} (${sourceLabel}): no license field (add to EXCEPTIONS after verifying)`,
    )
  } else if (!isAllowed(license)) {
    violations.push(`${name} (${sourceLabel}): ${license}`)
  }
}

for (const [path, info] of Object.entries(lock.packages)) {
  const idx = path.lastIndexOf('node_modules/')
  if (idx === -1) continue // workspace roots
  if (info.dev || info.link) continue
  const name = path.slice(idx + 'node_modules/'.length)
  checkEntry(name, info.license, 'lockfile-prod')
}

const { resolved, missing } = collectShippedClosure()
for (const [name, { pkg }] of resolved) {
  const raw = typeof pkg.license === 'string' ? pkg.license : pkg.license?.type
  checkEntry(name, raw, 'shipped-runtime')
}

if (missing.size > 0) {
  for (const name of missing) {
    violations.push(`${name} (shipped-runtime): imported at runtime but missing from node_modules`)
  }
}

if (violations.length > 0) {
  console.error('Disallowed or unknown licenses in production/shipped runtime dependencies:\n')
  for (const v of violations) console.error(`  ${v}`)
  console.error('\nAllowlist lives in tools/check-licenses.mjs.')
  process.exit(1)
}

console.log(
  `All production and shipped runtime npm dependency licenses (${resolved.length} shipped packages) are within the allowlist.`,
)
