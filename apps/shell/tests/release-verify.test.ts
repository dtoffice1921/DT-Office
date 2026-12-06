import { createHash, generateKeyPairSync, sign as cryptoSign } from 'node:crypto'
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
// @ts-expect-error -- plain ESM release verification helper
import {
  EXPECTED_APP_MODULES,
  findMacAppBundles,
  findWinUnpackedDirs,
  verifyMacAppBundle,
  verifyWinUnpacked,
} from '../../../scripts/release-verify.mjs'
// @ts-expect-error -- plain CommonJS afterAllArtifactBuild hook
import { buildReleaseVerifyInvocations, isReleasePublishBuild } from '../build/notarize-dmg.js'
import { UPDATE_MANIFEST_DOMAIN_V1 } from '../src/shared/update-signing'

const tempDirs: string[] = []

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

function makeFakeMacApp(opts?: { withMainModule?: string; omitRendererIndexFor?: string }): string {
  const root = mkdtempSync(join(tmpdir(), 'release-verify-'))
  tempDirs.push(root)
  const appPath = join(root, 'mac-arm64', 'DTOffice.app')
  const resources = join(appPath, 'Contents', 'Resources')
  mkdirSync(join(resources, 'native'), { recursive: true })
  writeFileSync(join(resources, 'native', 'xlsx-sidecar'), 'macho-placeholder')
  writeFileSync(join(resources, 'app.asar'), 'asar-placeholder')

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

function makeFakeWinRelease(opts?: {
  omitSidecar?: boolean
  omitAsar?: boolean
  omitExe?: boolean
  omitSig?: boolean
  withMainModule?: string
  tamperSig?: boolean
}) {
  const root = mkdtempSync(join(tmpdir(), 'release-verify-win-'))
  tempDirs.push(root)
  const winUnpackedDir = join(root, 'win-unpacked')
  const resources = join(winUnpackedDir, 'resources')
  mkdirSync(join(resources, 'native'), { recursive: true })
  if (!opts?.omitSidecar) {
    writeFileSync(join(resources, 'native', 'xlsx-sidecar.exe'), 'pe-placeholder')
  }
  if (!opts?.omitAsar) {
    writeFileSync(join(resources, 'app.asar'), 'asar-placeholder')
  }
  for (const mod of EXPECTED_APP_MODULES) {
    const preloadDir = join(resources, 'modules', mod, 'preload')
    const rendererDir = join(resources, 'modules', mod, 'renderer')
    mkdirSync(preloadDir, { recursive: true })
    mkdirSync(rendererDir, { recursive: true })
    writeFileSync(join(preloadDir, 'index.js'), '// preload')
    writeFileSync(join(rendererDir, 'index.html'), '<html></html>')
    if (opts?.withMainModule === mod) {
      const mainDir = join(resources, 'modules', mod, 'main')
      mkdirSync(mainDir, { recursive: true })
      writeFileSync(join(mainDir, 'index.js'), '// redundant main')
    }
  }

  const exeBytes = Buffer.from('fake-nsis-installer-payload')
  const installerExePath = join(root, 'DTOffice Setup 1.0.8.exe')
  if (!opts?.omitExe) {
    writeFileSync(installerExePath, exeBytes)
  }

  const { publicKey, privateKey } = generateKeyPairSync('ed25519', {
    publicKeyEncoding: { type: 'spki', format: 'pem' },
    privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
  })
  const sigPath = `${installerExePath}.sig`
  if (!opts?.omitSig) {
    const sha512 = createHash('sha512').update(exeBytes).digest('base64')
    const file = basename(installerExePath)
    const canonical = [
      UPDATE_MANIFEST_DOMAIN_V1,
      'win32',
      '1.0.8',
      file,
      String(exeBytes.length),
      sha512,
    ].join('\n')
    const signature = cryptoSign(null, Buffer.from(canonical, 'utf8'), privateKey).toString(
      'base64',
    )
    const manifest = {
      v: 1,
      platform: 'win32',
      version: '1.0.8',
      file,
      size: exeBytes.length,
      sha512,
      signature: opts?.tamperSig ? 'AAAA' : signature,
    }
    writeFileSync(sigPath, JSON.stringify(manifest))
  }

  return { root, winUnpackedDir, installerExePath, sigPath, publicKey }
}

describe('scripts/release-verify.mjs (verifyWinUnpacked)', () => {
  it('passes for complete win-unpacked + .exe + valid signed .exe.sig verified with verifySignedUpdateArtifact', async () => {
    const { root, winUnpackedDir, installerExePath, sigPath, publicKey } = makeFakeWinRelease()
    const res = await verifyWinUnpacked({
      winUnpackedDir,
      installerExePath,
      sigPath,
      expectedVersion: '1.0.8',
      currentVersion: '1.0.7',
      publicKeys: [publicKey],
      requireSigVerification: true,
    })
    expect(res.modules).toEqual(expect.arrayContaining([...EXPECTED_APP_MODULES]))
    expect(res.manifest?.version).toBe('1.0.8')
    expect(findWinUnpackedDirs(root)).toEqual([winUnpackedDir])
  })

  it('fails on missing xlsx-sidecar.exe, app.asar, modules/*/main, missing .exe, missing .sig, or invalid .sig', async () => {
    const noSidecar = makeFakeWinRelease({ omitSidecar: true })
    await expect(
      verifyWinUnpacked({
        winUnpackedDir: noSidecar.winUnpackedDir,
        installerExePath: noSidecar.installerExePath,
        expectedVersion: '1.0.8',
        publicKeys: [noSidecar.publicKey],
      }),
    ).rejects.toThrow(/xlsx-sidecar\.exe missing/i)

    const noAsar = makeFakeWinRelease({ omitAsar: true })
    await expect(
      verifyWinUnpacked({
        winUnpackedDir: noAsar.winUnpackedDir,
        installerExePath: noAsar.installerExePath,
        expectedVersion: '1.0.8',
        publicKeys: [noAsar.publicKey],
      }),
    ).rejects.toThrow(/app\.asar missing/i)

    const withMain = makeFakeWinRelease({ withMainModule: 'sheets' })
    await expect(
      verifyWinUnpacked({
        winUnpackedDir: withMain.winUnpackedDir,
        installerExePath: withMain.installerExePath,
        expectedVersion: '1.0.8',
        publicKeys: [withMain.publicKey],
      }),
    ).rejects.toThrow(/Unexpected entries inside.*modules\/sheets: \[main\]/i)

    const noExe = makeFakeWinRelease({ omitExe: true })
    await expect(
      verifyWinUnpacked({
        winUnpackedDir: noExe.winUnpackedDir,
        installerExePath: noExe.installerExePath,
        expectedVersion: '1.0.8',
        publicKeys: [noExe.publicKey],
      }),
    ).rejects.toThrow(/Windows installer \.exe missing/i)

    const noSig = makeFakeWinRelease({ omitSig: true })
    await expect(
      verifyWinUnpacked({
        winUnpackedDir: noSig.winUnpackedDir,
        installerExePath: noSig.installerExePath,
        expectedVersion: '1.0.8',
        publicKeys: [noSig.publicKey],
      }),
    ).rejects.toThrow(/Detached Windows \.exe\.sig manifest missing/i)

    const badSig = makeFakeWinRelease({ tamperSig: true })
    await expect(
      verifyWinUnpacked({
        winUnpackedDir: badSig.winUnpackedDir,
        installerExePath: badSig.installerExePath,
        expectedVersion: '1.0.8',
        publicKeys: [badSig.publicKey],
      }),
    ).rejects.toThrow(/verification failed/i)
  })
})

describe('build/notarize-dmg.js release* / --publish always guard', () => {
  it('never passes --allow-unsigned when releasing (--publish always / DTOFFICE_RELEASE_PUBLISH / DTOFFICE_REQUIRE_UPDATE_SIG)', () => {
    const outDir = '/tmp/release-out'
    const exePath = `${outDir}/DTOffice Setup 1.0.7.exe`
    const macAppPath = `${outDir}/mac-arm64/DTOffice.app`
    const winUnpacked = `${outDir}/win-unpacked`
    const dmgPath = `${outDir}/DTOffice-1.0.7-arm64.dmg`
    const existing = new Set([winUnpacked, macAppPath, '/verify.mjs'])
    const existsFn = (p: string) => existing.has(p)

    const releaseSignals = [
      { env: { DTOFFICE_REQUIRE_UPDATE_SIG: '1' }, argv: [], packager: undefined },
      { env: { DTOFFICE_RELEASE_PUBLISH: '1' }, argv: [], packager: undefined },
      {
        env: {},
        argv: ['node', 'electron-builder', '--mac', '--publish', 'always'],
        packager: undefined,
      },
      {
        env: {},
        argv: ['node', 'electron-builder', '--win', '--publish=always'],
        packager: undefined,
      },
      {
        env: {},
        argv: [],
        packager: {
          packagerOptions: { publish: 'always' },
          appInfo: { version: '1.0.7', productFilename: 'DTOffice' },
        },
      },
    ]

    for (const sig of releaseSignals) {
      const result = {
        outDir,
        artifactPaths: [dmgPath, exePath],
        packager: sig.packager ?? { appInfo: { version: '1.0.7', productFilename: 'DTOffice' } },
      }
      expect(isReleasePublishBuild(result, sig.env, sig.argv)).toBe(true)
      const invocations = buildReleaseVerifyInvocations({
        result,
        env: sig.env,
        argv: sig.argv,
        platform: 'darwin',
        verifyScript: '/verify.mjs',
        existsFn,
      })
      expect(invocations).toHaveLength(2)
      for (const args of invocations) {
        expect(args).not.toContain('--allow-unsigned')
      }
      expect(invocations[0]).toContain('--sig')
    }
  })

  it('passes --allow-unsigned only for unsigned local contributor builds (dist:mac / dist:win)', () => {
    const outDir = '/tmp/dist-out'
    const exePath = `${outDir}/DTOffice Setup 1.0.7.exe`
    const macAppPath = `${outDir}/mac-arm64/DTOffice.app`
    const winUnpacked = `${outDir}/win-unpacked`
    const existing = new Set([winUnpacked, macAppPath, '/verify.mjs'])
    const existsFn = (p: string) => existing.has(p)

    const result = {
      outDir,
      artifactPaths: [`${outDir}/DTOffice-1.0.7-arm64.dmg`, exePath],
      packager: { appInfo: { version: '1.0.7', productFilename: 'DTOffice' } },
    }
    expect(isReleasePublishBuild(result, {}, ['node', 'electron-builder', '--mac'])).toBe(false)
    const invocations = buildReleaseVerifyInvocations({
      result,
      env: {},
      argv: ['node', 'electron-builder', '--mac'],
      platform: 'darwin',
      verifyScript: '/verify.mjs',
      existsFn,
    })
    expect(invocations).toHaveLength(2)
    expect(invocations[0]).toContain('--allow-unsigned')
    expect(invocations[1]).toContain('--allow-unsigned')
  })
})
