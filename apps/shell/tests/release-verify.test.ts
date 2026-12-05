import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
// @ts-expect-error -- plain ESM release verification helper
import {
  EXPECTED_APP_MODULES,
  findMacAppBundles,
  verifyMacAppBundle,
} from '../../../scripts/release-verify.mjs'

const tempDirs: string[] = []

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

function makeFakeMacApp(opts?: { withMainModule?: string; omitRendererIndexFor?: string }): string {
  const root = mkdtempSync(join(tmpdir(), 'release-verify-'))
  tempDirs.push(root)
  const appPath = join(root, 'mac-arm64', 'DT Office.app')
  const resources = join(appPath, 'Contents', 'Resources')
  mkdirSync(join(resources, 'native'), { recursive: true })
  writeFileSync(join(resources, 'native', 'xlsx-sidecar'), 'macho-placeholder')

  for (const mod of EXPECTED_APP_MODULES) {
    const preloadDir = join(resources, 'modules', mod, 'preload')
    const rendererDir = join(resources, 'modules', mod, 'renderer')
    mkdirSync(preloadDir, { recursive: true })
    mkdirSync(rendererDir, { recursive: true })
    writeFileSync(join(preloadDir, 'index.js'), '// preload')
    if (opts?.omitRendererIndexFor !== mod) {
      writeFileSync(join(rendererDir, 'index.html'), '<html></html>')
    }
    if (opts?.withMainModule === mod) {
      const mainDir = join(resources, 'modules', mod, 'main')
      mkdirSync(mainDir, { recursive: true })
      writeFileSync(join(mainDir, 'index.js'), '// redundant main')
    }
  }
  return appPath
}

describe('scripts/release-verify.mjs', () => {
  it('passes for an arm64-only bundle with arm64 xlsx-sidecar, preload+renderer modules only, and valid deep codesign', () => {
    const appPath = makeFakeMacApp()
    const calls: Array<{ file: string; args: string[] }> = []
    const res = verifyMacAppBundle({
      appPath,
      includeMacX64: false,
      requireCodesign: true,
      execFn: ((file: string, args: string[]) => {
        calls.push({ file, args })
        if (file === 'lipo') return 'arm64\n'
        return ''
      }) as never,
    })

    expect(res.archs).toEqual(['arm64'])
    expect(res.modules).toEqual(expect.arrayContaining([...EXPECTED_APP_MODULES]))
    expect(calls[0]).toEqual({
      file: 'lipo',
      args: ['-archs', join(appPath, 'Contents', 'Resources', 'native', 'xlsx-sidecar')],
    })
    expect(calls[1]).toEqual({
      file: 'codesign',
      args: ['--verify', '--deep', '--strict', '--verbose=2', appPath],
    })
    expect(findMacAppBundles(join(appPath, '..', '..'))).toEqual([appPath])
  })

  it('fails when arm64-only bundle ships fat x86_64+arm64 xlsx-sidecar, while universal mode requires both', () => {
    const appPath = makeFakeMacApp()
    const lipoFat = vi.fn((file: string) => (file === 'lipo' ? 'x86_64 arm64\n' : ''))
    expect(() =>
      verifyMacAppBundle({ appPath, includeMacX64: false, execFn: lipoFat as never }),
    ).toThrow(/arm64-only xlsx-sidecar.*x86_64, arm64/i)

    expect(
      verifyMacAppBundle({ appPath, includeMacX64: true, execFn: lipoFat as never }).archs,
    ).toEqual(['x86_64', 'arm64'])

    const lipoArmOnly = vi.fn((file: string) => (file === 'lipo' ? 'arm64\n' : ''))
    expect(() =>
      verifyMacAppBundle({ appPath, includeMacX64: true, execFn: lipoArmOnly as never }),
    ).toThrow(/missing x86_64 slice/i)
  })

  it('fails if Resources/modules contains main/ or misses renderer/index.html or fails codesign', () => {
    const withMain = makeFakeMacApp({ withMainModule: 'docs' })
    expect(() =>
      verifyMacAppBundle({
        appPath: withMain,
        includeMacX64: false,
        execFn: ((file: string) => (file === 'lipo' ? 'arm64\n' : '')) as never,
      }),
    ).toThrow(/Unexpected entries inside.*modules\/docs: \[main\]/i)

    const missingHtml = makeFakeMacApp({ omitRendererIndexFor: 'slides' })
    expect(() =>
      verifyMacAppBundle({
        appPath: missingHtml,
        includeMacX64: false,
        execFn: ((file: string) => (file === 'lipo' ? 'arm64\n' : '')) as never,
      }),
    ).toThrow(/Missing renderer index\.html/i)

    const goodApp = makeFakeMacApp()
    expect(() =>
      verifyMacAppBundle({
        appPath: goodApp,
        includeMacX64: false,
        requireCodesign: true,
        execFn: ((file: string) => {
          if (file === 'lipo') return 'arm64\n'
          throw new Error('a sealed resource is missing or invalid')
        }) as never,
      }),
    ).toThrow(/codesign --verify --deep --strict failed/i)
  })
})
