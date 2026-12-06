#!/usr/bin/env node
/**
 * Post-build verification gate for macOS `.app` and Windows `win-unpacked` release bundles:
 *   macOS:
 *     1. `lipo -archs` on `Contents/Resources/native/xlsx-sidecar` must match arm64-only
 *        (or universal `x86_64` + `arm64` when `DTOFFICE_MAC_X64=1`).
 *     2. `Contents/Resources/app.asar` and `modules/` (ONLY `preload` and
 *        `renderer/index.html` for all 6 modules) exist cleanly.
 *     3. `codesign --verify --deep --strict` across the `.app` when signed.
 *   Windows:
 *     1. `resources/native/xlsx-sidecar.exe` and `resources/app.asar` exist.
 *     2. `resources/modules/` contains ONLY `preload` and `renderer/index.html` for all 6 modules.
 *     3. Installer `.exe` and detached `.exe.sig` exist and pass `verifySignedUpdateArtifact`.
 */
import { execFileSync } from 'node:child_process'
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import {
  UPDATE_PUBLIC_KEYS,
  verifySignedUpdateArtifact,
} from '../apps/shell/src/shared/update-signing.ts'

export const EXPECTED_APP_MODULES = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html']

function requireDirectory(dirPath, label) {
  if (!existsSync(dirPath) || !statSync(dirPath).isDirectory()) {
    throw new Error(`${label} not found: ${dirPath}`)
  }
}

function requireFile(filePath, label) {
  if (!existsSync(filePath) || !statSync(filePath).isFile()) {
    throw new Error(`${label} missing: ${filePath}`)
  }
}

function resolveDefaultAppVersion() {
  const pkgPath = resolve(dirnameFromHere(), '../apps/shell/package.json')
  return JSON.parse(readFileSync(pkgPath, 'utf8')).version
}

/** Verify packaged modules directory contains all 6 modules with only preload and renderer/index.html. */
export function verifyModulesTree(modulesDir) {
  requireDirectory(modulesDir, 'Packaged modules directory')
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
    requireFile(join(modDir, 'renderer', 'index.html'), 'Missing renderer index.html')
  }
  return presentModules
}

export function findMacAppBundles(outDir, productName = 'DTOffice') {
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

export function findWinUnpackedDirs(outDir) {
  const found = []
  for (const dirName of ['win-unpacked', 'win-arm64-unpacked']) {
    const candidate = join(outDir, dirName)
    if (existsSync(candidate) && statSync(candidate).isDirectory()) {
      found.push(candidate)
    }
  }
  return found
}

export function verifyMacAppBundle({
  appPath,
  includeMacX64 = (process.env.DTOFFICE_MAC_X64 ?? process.env.GENOFFICE_MAC_X64) === '1',
  requireCodesign = true,
  execFn = execFileSync,
}) {
  const resolvedApp = resolve(appPath)
  requireDirectory(resolvedApp, 'macOS app bundle')

  const resourcesDir = join(resolvedApp, 'Contents', 'Resources')
  requireDirectory(resourcesDir, 'Contents/Resources directory')
  requireFile(join(resourcesDir, 'app.asar'), 'Packaged app.asar')

  // 1. Verify xlsx-sidecar architecture matches target packaging mode
  const sidecarPath = join(resourcesDir, 'native', 'xlsx-sidecar')
  requireFile(sidecarPath, 'Packaged xlsx-sidecar')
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
  const presentModules = verifyModulesTree(join(resourcesDir, 'modules'))

  // 3. Verify deep strict codesign on the entire .app bundle when signed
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

/**
 * Post-build verification gate for Windows `win-unpacked` directory + NSIS `.exe` installer.
 */
export async function verifyWinUnpacked({
  winUnpackedDir,
  installerExePath,
  sigPath = installerExePath ? `${installerExePath}.sig` : '',
  expectedVersion,
  currentVersion = '0.0.0',
  publicKeys = UPDATE_PUBLIC_KEYS,
  requireSigVerification = true,
  verifyArtifactFn = verifySignedUpdateArtifact,
}) {
  const resolvedWinDir = resolve(winUnpackedDir)
  requireDirectory(resolvedWinDir, 'Windows win-unpacked directory')

  const resourcesDir = join(resolvedWinDir, 'resources')
  requireDirectory(resourcesDir, 'Windows resources directory')
  requireFile(join(resourcesDir, 'native', 'xlsx-sidecar.exe'), 'Packaged xlsx-sidecar.exe')
  requireFile(join(resourcesDir, 'app.asar'), 'Packaged app.asar')

  const presentModules = verifyModulesTree(join(resourcesDir, 'modules'))

  if (!installerExePath) {
    throw new Error('Windows installer .exe path is required')
  }
  const resolvedExe = resolve(installerExePath)
  requireFile(resolvedExe, 'Windows installer .exe')

  let verifiedManifest = null
  if (requireSigVerification) {
    const resolvedSig = resolve(sigPath || `${resolvedExe}.sig`)
    requireFile(resolvedSig, 'Detached Windows .exe.sig manifest')
    const targetVersion = expectedVersion || resolveDefaultAppVersion()
    const outcome = await verifyArtifactFn({
      filePath: resolvedExe,
      sigPath: resolvedSig,
      expectedVersion: targetVersion,
      currentVersion,
      platform: 'win32',
      publicKeys,
      requireSha512: false,
    })
    if (!outcome?.ok) {
      throw new Error(
        `Windows installer .sig verification failed for ${resolvedExe}: ${outcome?.error || outcome?.reason || 'unknown error'}`,
      )
    }
    verifiedManifest = outcome.manifest ?? null
  }

  return {
    winUnpackedDir: resolvedWinDir,
    installerExePath: resolvedExe,
    modules: presentModules,
    manifest: verifiedManifest,
  }
}

function parseCliArgs(argv) {
  let appPath = ''
  let winUnpackedDir = ''
  let installerExePath = ''
  let sigPath = ''
  let expectedVersion = ''
  let includeMacX64 = (process.env.DTOFFICE_MAC_X64 ?? process.env.GENOFFICE_MAC_X64) === '1'
  let requireCodesign = true
  for (let i = 2; i < argv.length; i++) {
    const arg = argv[i]
    if (arg === '--app' && argv[i + 1]) appPath = argv[++i]
    else if (arg === '--win-unpacked' && argv[i + 1]) winUnpackedDir = argv[++i]
    else if (arg === '--exe' && argv[i + 1]) installerExePath = argv[++i]
    else if (arg === '--sig' && argv[i + 1]) sigPath = argv[++i]
    else if (arg === '--version' && argv[i + 1]) expectedVersion = argv[++i]
    else if (arg === '--universal') includeMacX64 = true
    else if (arg === '--allow-unsigned') requireCodesign = false
    else throw new Error(`Unknown argument: ${arg}`)
  }
  return {
    appPath,
    winUnpackedDir,
    installerExePath,
    sigPath,
    expectedVersion,
    includeMacX64,
    requireCodesign,
  }
}

async function runCli() {
  const opts = parseCliArgs(process.argv)
  if (opts.winUnpackedDir) {
    const verifiedWin = await verifyWinUnpacked({
      winUnpackedDir: opts.winUnpackedDir,
      installerExePath: opts.installerExePath,
      sigPath: opts.sigPath || undefined,
      expectedVersion: opts.expectedVersion || undefined,
      requireSigVerification: opts.requireCodesign,
    })
    console.log(
      `[release-verify] OK (win32): ${verifiedWin.winUnpackedDir} (modules=${verifiedWin.modules.length}, sig=${opts.requireCodesign ? 'verified' : 'skipped'})`,
    )
    return
  }

  if (!opts.appPath) {
    const defaultOut = resolve(dirnameFromHere(), '../apps/shell/release')
    const foundMac = findMacAppBundles(defaultOut)
    if (foundMac.length === 0) {
      console.error(
        'Usage: node scripts/release-verify.mjs --app "<path-to-DTOffice.app>" [--universal] [--allow-unsigned]\n' +
          '   or: node scripts/release-verify.mjs --win-unpacked "<path-to-win-unpacked>" --exe "<installer.exe>" [--sig "<installer.exe.sig>"] [--version <x.y.z>] [--allow-unsigned]',
      )
      process.exit(2)
    }
    opts.appPath = foundMac[0]
  }
  const verified = verifyMacAppBundle(opts)
  console.log(
    `[release-verify] OK (darwin): ${verified.appPath} (sidecar=${verified.archs.join(',')}, modules=${verified.modules.length})`,
  )
}

function dirnameFromHere() {
  return resolve(fileURLToPath(import.meta.url), '..')
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  runCli().catch((err) => {
    console.error(`[release-verify] ${err instanceof Error ? err.message : String(err)}`)
    process.exit(1)
  })
}
