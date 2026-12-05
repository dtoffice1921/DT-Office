#!/usr/bin/env node
/**
 * Post-build verification gate for macOS `.app` release bundles:
 *   1. `lipo -archs` on `Contents/Resources/native/xlsx-sidecar` must be strictly
 *      `['arm64']` when packaging arm64-only (or include both `x86_64` and `arm64`
 *      when `GENOFFICE_MAC_X64=1`).
 *   2. `codesign --verify --deep --strict` across the full `.app` bundle.
 *   3. `Contents/Resources/modules/` contains ONLY `preload` and `renderer` for
 *      every editor module (no redundant `main/` bundles).
 */
import { execFileSync } from 'node:child_process'
import { existsSync, readdirSync, statSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

export const EXPECTED_APP_MODULES = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html']

export function findMacAppBundles(outDir, productName = 'DT Office') {
  const appFile = `${productName}.app`
  const found = []
  for (const dirName of ['mac-arm64', 'mac-universal', 'mac-x64', 'mac']) {
    const candidate = join(outDir, dirName, appFile)
    if (existsSync(candidate) && statSync(candidate).isDirectory()) {
      found.push(candidate)
    }
  }
  return found
}

export function verifyMacAppBundle({
  appPath,
  includeMacX64 = process.env.GENOFFICE_MAC_X64 === '1',
  requireCodesign = true,
  execFn = execFileSync,
}) {
  const resolvedApp = resolve(appPath)
  if (!existsSync(resolvedApp) || !statSync(resolvedApp).isDirectory()) {
    throw new Error(`macOS app bundle not found: ${resolvedApp}`)
  }

  const resourcesDir = join(resolvedApp, 'Contents', 'Resources')
  if (!existsSync(resourcesDir) || !statSync(resourcesDir).isDirectory()) {
    throw new Error(`Contents/Resources directory missing inside ${resolvedApp}`)
  }

  // 1. Verify xlsx-sidecar architecture matches target packaging mode
  const sidecarPath = join(resourcesDir, 'native', 'xlsx-sidecar')
  if (!existsSync(sidecarPath) || !statSync(sidecarPath).isFile()) {
    throw new Error(`Packaged xlsx-sidecar missing: ${sidecarPath}`)
  }
  const archOutput = String(execFn('lipo', ['-archs', sidecarPath], { encoding: 'utf8' })).trim()
  const archs = archOutput.split(/\s+/).filter(Boolean)
  if (!includeMacX64) {
    if (archs.length !== 1 || archs[0] !== 'arm64') {
      throw new Error(
        `arm64-only build must ship arm64-only xlsx-sidecar, got [${archs.join(', ')}] at ${sidecarPath}`,
      )
    }
  } else {
    for (const reqArch of ['x86_64', 'arm64']) {
      if (!archs.includes(reqArch)) {
        throw new Error(
          `Universal build missing ${reqArch} slice in xlsx-sidecar: [${archs.join(', ')}]`,
        )
      }
    }
  }

  // 2. Verify modules/ contains ONLY preload and renderer for every module
  const modulesDir = join(resourcesDir, 'modules')
  if (!existsSync(modulesDir) || !statSync(modulesDir).isDirectory()) {
    throw new Error(`Packaged modules directory missing: ${modulesDir}`)
  }
  const presentModules = readdirSync(modulesDir, { withFileTypes: true })
    .filter((entry) => !entry.name.startsWith('.'))
    .map((entry) => entry.name)
  for (const requiredMod of EXPECTED_APP_MODULES) {
    if (!presentModules.includes(requiredMod)) {
      throw new Error(`Missing packaged module directory: ${join(modulesDir, requiredMod)}`)
    }
  }
  for (const modName of presentModules) {
    const modDir = join(modulesDir, modName)
    if (!statSync(modDir).isDirectory()) {
      throw new Error(`Unexpected non-directory entry under modules/: ${modDir}`)
    }
    const subEntries = readdirSync(modDir).filter((name) => !name.startsWith('.'))
    const unexpected = subEntries.filter((name) => name !== 'preload' && name !== 'renderer')
    if (unexpected.length > 0) {
      throw new Error(
        `Unexpected entries inside ${modDir}: [${unexpected.join(', ')}] (expected only preload and renderer)`,
      )
    }
    const preloadDir = join(modDir, 'preload')
    if (!existsSync(preloadDir) || readdirSync(preloadDir).length === 0) {
      throw new Error(`Missing or empty preload directory: ${preloadDir}`)
    }
    const rendererIndex = join(modDir, 'renderer', 'index.html')
    if (!existsSync(rendererIndex)) {
      throw new Error(`Missing renderer index.html: ${rendererIndex}`)
    }
  }

  // 3. Verify deep strict codesign on the entire .app bundle
  if (requireCodesign) {
    try {
      execFn('codesign', ['--verify', '--deep', '--strict', '--verbose=2', resolvedApp], {
        encoding: 'utf8',
      })
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err)
      throw new Error(`codesign --verify --deep --strict failed for ${resolvedApp}: ${msg}`, {
        cause: err,
      })
    }
  }

  return { appPath: resolvedApp, archs, modules: presentModules }
}

function parseCliArgs(argv) {
  let appPath = ''
  let includeMacX64 = process.env.GENOFFICE_MAC_X64 === '1'
  let requireCodesign = true
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i]
    if (arg === '--app' && argv[i + 1]) appPath = argv[++i]
    else if (arg === '--universal') includeMacX64 = true
    else if (arg === '--allow-unsigned') requireCodesign = false
    else throw new Error(`Unknown argument: ${arg}`)
  }
  return { appPath, includeMacX64, requireCodesign }
}

function runCli() {
  const opts = parseCliArgs(process.argv)
  if (!opts.appPath) {
    const defaultOut = resolve(dirnameFromHere(), '../apps/shell/release')
    const found = findMacAppBundles(defaultOut)
    if (found.length === 0) {
      console.error(
        'Usage: node scripts/release-verify.mjs --app "<path-to-DT Office.app>" [--universal] [--allow-unsigned]',
      )
      process.exit(2)
    }
    opts.appPath = found[0]
  }
  const verified = verifyMacAppBundle(opts)
  console.log(
    `[release-verify] OK: ${verified.appPath} (sidecar=${verified.archs.join(',')}, modules=${verified.modules.length})`,
  )
}

function dirnameFromHere() {
  return resolve(fileURLToPath(import.meta.url), '..')
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  try {
    runCli()
  } catch (err) {
    console.error(`[release-verify] ${err instanceof Error ? err.message : String(err)}`)
    process.exit(1)
  }
}
