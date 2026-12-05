#!/usr/bin/env node
/**
 * Verifies built `out/renderer` browser bundles for all 6 editor modules + shell
 * contain zero Node/Electron secret-store modules or raw secret tokens
 * (`secret-store`, `node:fs`, `node:path`, `keytar`, `enc:v1:`, `safeStorage`,
 * `registerSecretCipher`, `SECRET_CIPHER_UNREGISTERED`).
 */
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { extname, join, relative, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

export const RENDERER_APPS = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html', 'shell']

export const FORBIDDEN_RENDERER_PATTERNS = [
  { name: 'secret-store module', regex: /\bsecret-store\b/ },
  { name: 'node:fs', regex: /\bnode:fs\b/ },
  { name: 'node:path', regex: /\bnode:path\b/ },
  { name: 'keytar', regex: /\bkeytar\b/ },
  { name: 'encrypted secret prefix', regex: /enc:v1:/ },
  { name: 'registerSecretCipher', regex: /\bregisterSecretCipher\b/ },
  { name: 'SECRET_CIPHER_UNREGISTERED', regex: /\bSECRET_CIPHER_UNREGISTERED\b/ },
  { name: 'Electron safeStorage', regex: /\bsafeStorage\b/ },
]

const TEXT_BUNDLE_EXTS = new Set(['.js', '.mjs', '.cjs', '.html'])

function walkTextBundles(dir) {
  const files = []
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name)
    if (entry.isDirectory()) {
      files.push(...walkTextBundles(full))
    } else if (TEXT_BUNDLE_EXTS.has(extname(entry.name).toLowerCase())) {
      files.push(full)
    }
  }
  return files
}

export function scanRendererBundles(repoRoot) {
  const findings = []
  let scannedFiles = 0

  for (const appName of RENDERER_APPS) {
    const rendererDir = join(repoRoot, 'apps', appName, 'out', 'renderer')
    if (!existsSync(rendererDir)) {
      findings.push({
        app: appName,
        file: relative(repoRoot, rendererDir),
        pattern: 'missing out/renderer directory (run npm run build:all first)',
      })
      continue
    }
    const files = walkTextBundles(rendererDir)
    if (files.length === 0) {
      findings.push({
        app: appName,
        file: relative(repoRoot, rendererDir),
        pattern: 'empty out/renderer directory',
      })
      continue
    }
    for (const file of files) {
      scannedFiles++
      const text = readFileSync(file, 'utf8')
      for (const rule of FORBIDDEN_RENDERER_PATTERNS) {
        if (rule.regex.test(text)) {
          findings.push({
            app: appName,
            file: relative(repoRoot, file),
            pattern: rule.name,
          })
        }
      }
    }
  }

  return { scannedFiles, findings }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const repoRoot = resolve(fileURLToPath(import.meta.url), '../..')
  const { scannedFiles, findings } = scanRendererBundles(repoRoot)
  if (findings.length > 0) {
    console.error('[check-renderer-bundles] Forbidden secret/Node patterns detected in renderer output:')
    for (const f of findings) {
      console.error(`  - [${f.app}] ${f.file}: ${f.pattern}`)
    }
    process.exit(1)
  }
  console.log(
    `[check-renderer-bundles] OK: scanned ${scannedFiles} files across ${RENDERER_APPS.length} renderer bundles (clean)`,
  )
}
