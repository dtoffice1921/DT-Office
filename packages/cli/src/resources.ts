import { existsSync, readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { homedir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

/**
 * Two layouts: packaged (Resources/cli/dtoffice.cjs next to Resources/wasm,
 * Resources/native, Resources/ocr — see apps/shell/electron-builder.cjs) and
 * the dev checkout (packages/cli/{src,dist} inside the monorepo).
 */
function scriptDir(): string {
  if (typeof __dirname === 'string') return __dirname
  return dirname(fileURLToPath(import.meta.url))
}

let cachedResources: string | null | undefined
export function packagedResourcesDir(): string | null {
  if (cachedResources !== undefined) return cachedResources
  const candidate = resolve(scriptDir(), '..')
  cachedResources = existsSync(join(candidate, 'wasm', 'pdfium.wasm')) ? candidate : null
  return cachedResources
}

let cachedRepo: string | null | undefined
export function repoRoot(): string | null {
  if (cachedRepo !== undefined) return cachedRepo
  let dir = scriptDir()
  for (let i = 0; i < 6; i++) {
    const pkg = join(dir, 'package.json')
    if (existsSync(pkg)) {
      try {
        if (JSON.parse(readFileSync(pkg, 'utf-8')).name === 'dtoffice') {
          cachedRepo = dir
          return dir
        }
      } catch {}
    }
    const parent = dirname(dir)
    if (parent === dir) break
    dir = parent
  }
  cachedRepo = null
  return null
}

export function pdfiumWasmPath(): string {
  const override = process.env.DTOFFICE_PDFIUM_WASM ?? process.env.GENOFFICE_PDFIUM_WASM
  if (override) return override
  const packaged = packagedResourcesDir()
  if (packaged) return join(packaged, 'wasm', 'pdfium.wasm')
  const root = repoRoot()
  if (root) {
    try {
      return createRequire(join(root, 'package.json')).resolve('@embedpdf/pdfium/pdfium.wasm')
    } catch {}
  }
  throw new Error('pdfium.wasm not found (set DTOFFICE_PDFIUM_WASM)')
}

export function xlsxSidecarPath(): string | null {
  if (process.env.XLSX_SIDECAR_PATH) return process.env.XLSX_SIDECAR_PATH
  const executable = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
  const packaged = packagedResourcesDir()
  const candidates = [
    ...(packaged ? [join(packaged, 'native', executable)] : []),
    ...(repoRoot()
      ? [join(repoRoot()!, 'apps/sheets/native/xlsx-engine/target/release', executable)]
      : []),
  ]
  return candidates.find((p) => existsSync(p)) ?? null
}

export function ocrHelperPath(): string | null {
  const helper = process.platform === 'darwin' ? 'vision-ocr' : 'win-ocr.exe'
  const packaged = packagedResourcesDir()
  const candidates = [
    ...(packaged ? [join(packaged, 'ocr', helper)] : []),
    ...(repoRoot() ? [join(repoRoot()!, 'packages/pdf2docx/ocr-helper', helper)] : []),
  ]
  return candidates.find((p) => existsSync(p)) ?? null
}

/** skills/dtoffice/SKILL.md as shipped beside this bundle (Resources/cli/skills) or in the checkout. */
export function bundledSkillPath(): string | null {
  const packaged = packagedResourcesDir()
  const candidates = [
    ...(packaged ? [join(packaged, 'cli', 'skills', 'dtoffice', 'SKILL.md')] : []),
    ...(repoRoot() ? [join(repoRoot()!, 'skills', 'dtoffice', 'SKILL.md')] : []),
  ]
  return candidates.find((p) => existsSync(p)) ?? null
}

export interface AppLaunch {
  command: string
  args: string[]
}

/** How to start the DTOffice GUI: the app binary that hosts this CLI, an installed app, or the dev checkout. */
export function appLaunch(env: NodeJS.ProcessEnv = process.env): AppLaunch | null {
  const override = env.DTOFFICE_APP_BIN ?? env.GENOFFICE_APP_BIN
  if (override) return { command: override, args: [] }
  if (packagedResourcesDir() && process.versions.electron) {
    return { command: process.execPath, args: [] }
  }
  // a checkout drives its own build: an installed app may be older than this CLI
  const root = repoRoot()
  if (root) {
    const electron = devElectronBinary(root)
    if (electron) return { command: electron, args: [join(root, 'apps', 'shell')] }
  }
  const installed = installedAppBinaries(env).find((p) => existsSync(p))
  if (installed) return { command: installed, args: [] }
  return null
}

function installedAppBinaries(
  env: NodeJS.ProcessEnv,
  platform: NodeJS.Platform = process.platform,
  resources: string | null = packagedResourcesDir(),
): string[] {
  const productNames = ['DTOffice', 'DT Office', 'GenOffice']
  switch (platform) {
    case 'darwin':
      return [
        ...(resources ? productNames.map((name) => join(dirname(resources), 'MacOS', name)) : []),
        ...['/Applications', join(homedir(), 'Applications')].flatMap((root) =>
          productNames.map((name) => join(root, `${name}.app`, 'Contents', 'MacOS', name)),
        ),
      ]
    case 'win32': {
      const roots = [env.LOCALAPPDATA && join(env.LOCALAPPDATA, 'Programs'), env.ProgramFiles]
      return [
        ...(resources ? productNames.map((name) => join(dirname(resources), `${name}.exe`)) : []),
        ...roots.flatMap((root) =>
          root ? productNames.map((name) => join(root, name, `${name}.exe`)) : [],
        ),
      ]
    }
    default:
      return [
        ...(resources ? [appBinaryForResources(resources, platform)] : []),
        ...productNames.map((name) => join('/opt', name, 'genoffice')),
      ]
  }
}

export function appBinaryForResources(resources: string, platform: NodeJS.Platform): string {
  const install = dirname(resources)
  if (platform === 'darwin') return join(install, 'MacOS', 'DTOffice')
  if (platform === 'win32') return join(install, 'DTOffice.exe')
  return join(install, 'genoffice')
}

/**
 * The real Electron executable of the checkout, not the npm shim in
 * node_modules/.bin: the shim is a Node script that cannot be executed on
 * Windows and that swallows SIGKILL, orphaning the binary it spawned.
 */
function devElectronBinary(root: string): string | null {
  try {
    const resolved = createRequire(join(root, 'package.json'))('electron') as unknown
    return typeof resolved === 'string' && existsSync(resolved) ? resolved : null
  } catch {
    return null
  }
}
