#!/usr/bin/env node
/**
 * Ensure shared toolchain/UI package ranges stay identical across all workspaces
 * without hoisting them into the root package.json:
 *   typescript, vitest, electron, vite, react, react-dom
 */
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const TRACKED_TOOLS = ['typescript', 'vitest', 'electron', 'vite', 'react', 'react-dom']

function parseRootArg(argv) {
  for (let i = 2; i < argv.length; i++) {
    if (argv[i] === '--root' && argv[i + 1]) return resolve(argv[i + 1])
  }
  return resolve(dirname(fileURLToPath(import.meta.url)), '..')
}

function collectWorkspaceManifests(rootDir) {
  const manifests = []
  for (const group of ['apps', 'packages']) {
    const groupDir = join(rootDir, group)
    if (!existsSync(groupDir)) continue
    for (const entry of readdirSync(groupDir, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue
      const pkgPath = join(groupDir, entry.name, 'package.json')
      if (!existsSync(pkgPath)) continue
      const relPath = `${group}/${entry.name}/package.json`
      const pkg = JSON.parse(readFileSync(pkgPath, 'utf8'))
      manifests.push({ relPath, name: pkg.name ?? relPath, pkg })
    }
  }
  return manifests.sort((a, b) => a.relPath.localeCompare(b.relPath))
}

function checkToolingVersions(rootDir) {
  const manifests = collectWorkspaceManifests(rootDir)
  const mismatches = []
  const summary = []

  for (const pkgName of TRACKED_TOOLS) {
    const byRange = new Map()
    for (const { name, relPath, pkg } of manifests) {
      const range = pkg.dependencies?.[pkgName] ?? pkg.devDependencies?.[pkgName]
      if (typeof range !== 'string' || !range.trim()) continue
      if (!byRange.has(range)) byRange.set(range, [])
      byRange.get(range).push(`${name} (${relPath})`)
    }
    if (byRange.size > 1) {
      mismatches.push({ pkgName, byRange })
    } else if (byRange.size === 1) {
      const [onlyRange, consumers] = [...byRange.entries()][0]
      summary.push(`${pkgName}=${onlyRange} (${consumers.length} workspaces)`)
    }
  }

  return { mismatches, summary, scannedCount: manifests.length }
}

const rootDir = parseRootArg(process.argv)
const { mismatches, summary, scannedCount } = checkToolingVersions(rootDir)

if (mismatches.length > 0) {
  console.error('Workspace tooling version mismatch detected:')
  for (const { pkgName, byRange } of mismatches) {
    console.error(`\n  ${pkgName}:`)
    for (const [range, consumers] of byRange.entries()) {
      console.error(`    ${range}: ${consumers.join(', ')}`)
    }
  }
  process.exit(1)
}

console.log(
  `check-workspace-tooling-versions: OK (${scannedCount} workspaces; ${summary.join(', ')})`,
)
