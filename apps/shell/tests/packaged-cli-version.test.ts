import {
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readlinkSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'

const require = createRequire(import.meta.url)
const shellRoot = resolve(import.meta.dirname, '..')
const shellPackage = JSON.parse(readFileSync(resolve(shellRoot, 'package.json'), 'utf-8')) as {
  version: string
}
const CLI_BUNDLE_REL = '../../packages/cli/dist/dtoffice.cjs'

// ELF e_machine values the linux packaging guard reads out of the sidecar.
const ELF_X86_64 = 0x3e
const ELF_AARCH64 = 0xb7

interface Rebuild {
  script: string
  appVersion: string | undefined
}

/** A 20-byte ELF header (e_ident + e_machine) for the given architecture. */
function elfHeader(machine: number): Buffer {
  const header = Buffer.alloc(20)
  header.write('\x7fELF', 0, 'latin1')
  header.writeUInt16LE(machine, 18)
  return header
}

/**
 * Loads the real packaging config and drives its beforePack hook with a stand-in
 * CLI bundle: `rebuiltWith` is the version the fake rebuild bakes in, so the hook
 * sees exactly what a real DTOFFICE_APP_VERSION rebuild would leave behind.
 */
interface ExecCall {
  file: string
  args: string[]
}

function loadConfig(opts: {
  baked: string
  extraMetadataVersion?: string
  rebuildApplies?: boolean
  /** e_machine the fake linux sidecar reports (defaults to x86_64). */
  sidecarMachine?: number
  /** Architecture list `lipo -archs` returns for packed darwin sidecar. */
  sidecarArchs?: string
  /** Extra env for the packaged config, e.g. DTOFFICE_LINUX_ARM64=1. */
  env?: Record<string, string>
  /** Whether the fake linux sidecar exists at all (false → missing source). */
  sidecarExists?: boolean
}): {
  config: {
    beforePack: (context: { electronPlatformName: string }) => Promise<void>
    afterPack: (context: {
      electronPlatformName: string
      appOutDir: string
      packager?: { appInfo?: { productFilename?: string } }
    }) => Promise<void>
    extraMetadata?: { version?: string }
    extraResources: Array<{ from: string; to: string }>
    files?: string[]
    electronLanguages?: string[]
    compression?: string
    dmg?: { sign?: boolean; format?: string }
    linux?: { target?: Array<{ target: string; arch: string[] }> }
  }
  rebuilds: Rebuild[]
  execCalls: ExecCall[]
  oneByteFiles: string[]
} {
  const rebuilds: Rebuild[] = []
  const execCalls: ExecCall[] = []
  const oneByteFiles: string[] = []
  let baked = opts.baked
  const configModule = { exports: {} as Record<string, unknown> }
  runInNewContext(readFileSync(resolve(shellRoot, 'electron-builder.cjs'), 'utf8'), {
    module: configModule,
    __dirname: shellRoot,
    process: {
      platform: 'linux',
      arch: 'x64',
      env: { ...opts.env },
      execPath: '/usr/bin/node',
    },
    require: (id: string) => {
      if (id === './package.json') return shellPackage
      // Packing rewrites the real build output; the tests only record which
      // files it would have rewritten.
      if (id.replace(/\\/g, '/').endsWith('tools/one-byte-js.cjs')) {
        return {
          makeFileOneByte: (file: string) => {
            oneByteFiles.push(file)
            return null
          },
        }
      }
      if (id === 'node:child_process') {
        return {
          execFileSync: (file: string, args: string[], runOpts: { env?: NodeJS.ProcessEnv }) => {
            execCalls.push({ file, args })
            if (file === 'lipo' && args[0] === '-archs') {
              return opts.sidecarArchs ?? 'x86_64 arm64\n'
            }
            if (file === 'node' || String(args[0] ?? '').endsWith('build.mjs')) {
              rebuilds.push({ script: args[0], appVersion: runOpts.env?.DTOFFICE_APP_VERSION })
              if (opts.rebuildApplies !== false) baked = runOpts.env?.DTOFFICE_APP_VERSION ?? baked
            }
            return Buffer.from('')
          },
        }
      }
      if (id === 'node:fs') {
        return {
          ...require(id),
          renameSync: () => undefined,
          existsSync: (path: string) =>
            String(path).endsWith('xlsx-sidecar') || String(path).endsWith('xlsx-sidecar.exe')
              ? opts.sidecarExists !== false
              : true,
          readFileSync: (path: string, encoding: string) => {
            if (String(path).endsWith('dtoffice.cjs')) {
              return `const __cliAppVersion = ${JSON.stringify(baked)};\n`
            }
            // Packaging also gates on a generated third-party notice. Serve a
            // valid one so the CLI version check is what these tests exercise.
            if (String(path).endsWith('THIRD-PARTY-NOTICES.txt')) {
              return '@embedpdf/pdfium\nCopyright 2014 PDFium Authors\nApache License\n'
            }
            return require('node:fs').readFileSync(path, encoding as BufferEncoding)
          },
          // The linux packaging guard reads the sidecar's ELF header to learn
          // its architecture: serve the header of the requested one.
          openSync: () => 42,
          readSync: (_fd: number, buffer: Buffer, offset: number, length: number) => {
            const header = elfHeader(opts.sidecarMachine ?? ELF_X86_64)
            const count = Math.min(length, header.length)
            header.copy(buffer, offset, 0, count)
            return count
          },
          closeSync: () => undefined,
        }
      }
      return require(id)
    },
  })
  const config = configModule.exports as {
    beforePack: (context: { electronPlatformName: string }) => Promise<void>
    afterPack: (context: {
      electronPlatformName: string
      appOutDir: string
      packager?: { appInfo?: { productFilename?: string } }
    }) => Promise<void>
    extraMetadata?: { version?: string }
    extraResources: Array<{ from: string; to: string }>
    files?: string[]
    electronLanguages?: string[]
    compression?: string
    dmg?: { sign?: boolean; format?: string }
    linux?: { target?: Array<{ target: string; arch: string[] }> }
  }
  if (opts.extraMetadataVersion) {
    config.extraMetadata = { ...(config.extraMetadata ?? {}), version: opts.extraMetadataVersion }
  }
  return { config, rebuilds, execCalls, oneByteFiles }
}

describe('packaged CLI version agreement', () => {
  it('rebuilds the CLI bundle with the app version when the two disagree', async () => {
    const { config, rebuilds } = loadConfig({ baked: '9.9.9' })
    await config.beforePack({ electronPlatformName: 'linux' })
    expect(rebuilds).toHaveLength(1)
    expect(rebuilds[0].script.replace(/\\/g, '/').endsWith('packages/cli/build.mjs')).toBe(true)
    expect(rebuilds[0].appVersion).toBe(shellPackage.version)
  })

  it('uses the release version electron-builder injects into extraMetadata', async () => {
    const { config, rebuilds } = loadConfig({
      baked: shellPackage.version,
      extraMetadataVersion: '0.5.149',
    })
    await config.beforePack({ electronPlatformName: 'linux' })
    expect(rebuilds).toHaveLength(1)
    expect(rebuilds[0].appVersion).toBe('0.5.149')
  })

  it('rewrites big shipped bundles to one-byte text, but not the shell main process', async () => {
    const { config, oneByteFiles } = loadConfig({ baked: shellPackage.version })
    await config.beforePack({ electronPlatformName: 'linux' })
    for (const file of oneByteFiles) {
      const rel = file.replace(/\\/g, '/')
      expect(rel).toMatch(/\.(c|m)?js$/)
      expect(rel).not.toContain('/shell/out/main/')
      expect(rel).toMatch(/\/out\/(preload|renderer)\/|\/packages\/cli\/dist\/dtoffice\.cjs$/)
    }
  })

  it('keeps bundles as built when DTOFFICE_KEEP_WIDE_BUNDLES=1', async () => {
    const { config, oneByteFiles } = loadConfig({
      baked: shellPackage.version,
      env: { DTOFFICE_KEEP_WIDE_BUNDLES: '1' },
    })
    await config.beforePack({ electronPlatformName: 'linux' })
    expect(oneByteFiles).toEqual([])
  })

  it('leaves an already matching bundle alone', async () => {
    const { config, rebuilds } = loadConfig({ baked: shellPackage.version })
    await config.beforePack({ electronPlatformName: 'linux' })
    expect(rebuilds).toEqual([])
  })

  it('fails the package when the bundle still disagrees after the rebuild', async () => {
    const { config, rebuilds } = loadConfig({ baked: '9.9.9', rebuildApplies: false })
    await expect(config.beforePack({ electronPlatformName: 'linux' })).rejects.toThrow(
      /but the app ships/,
    )
    expect(rebuilds).toHaveLength(1)
  })

  it('packages the CLI bundle whose version the check reads', () => {
    const { config } = loadConfig({ baked: shellPackage.version })
    const shipped = (config as unknown as { extraResources: Array<{ from: string }> })
      .extraResources
    expect(shipped.some((entry) => entry.from === CLI_BUNDLE_REL)).toBe(true)
  })
})

describe('linux sidecar architecture guard', () => {
  it('packages an x86_64 sidecar into the x64 linux targets', async () => {
    const { config } = loadConfig({ baked: shellPackage.version, sidecarMachine: ELF_X86_64 })
    await config.beforePack({ electronPlatformName: 'linux' })
    const targets = config.linux?.target ?? []
    expect(targets.length).toBeGreaterThan(0)
    expect(targets.every((entry) => entry.arch[0] === 'x64')).toBe(true)
  })

  it('packages an aarch64 sidecar into the arm64 linux targets', async () => {
    const { config } = loadConfig({
      baked: shellPackage.version,
      sidecarMachine: ELF_AARCH64,
      env: { DTOFFICE_LINUX_ARM64: '1' },
    })
    await config.beforePack({ electronPlatformName: 'linux' })
    const targets = config.linux?.target ?? []
    expect(targets.length).toBeGreaterThan(0)
    expect(targets.every((entry) => entry.arch[0] === 'arm64')).toBe(true)
  })

  it('refuses an aarch64 sidecar in an x64 package', async () => {
    const { config } = loadConfig({ baked: shellPackage.version, sidecarMachine: ELF_AARCH64 })
    await expect(config.beforePack({ electronPlatformName: 'linux' })).rejects.toThrow(
      /linux sidecar is aarch64 but this package ships x86_64/,
    )
  })

  it('refuses an x86_64 sidecar in an arm64 package', async () => {
    const { config } = loadConfig({
      baked: shellPackage.version,
      sidecarMachine: ELF_X86_64,
      env: { DTOFFICE_LINUX_ARM64: '1' },
    })
    await expect(config.beforePack({ electronPlatformName: 'linux' })).rejects.toThrow(
      /linux sidecar is x86_64 but this package ships aarch64/,
    )
  })

  it('names the x64 sidecar candidates when the x64 source is missing', async () => {
    const { config } = loadConfig({ baked: shellPackage.version, sidecarExists: false })
    const message = await config.beforePack({ electronPlatformName: 'linux' }).then(
      () => '',
      (err: unknown) => (err as Error).message,
    )
    expect(message).toContain('x86_64-unknown-linux-gnu')
    expect(message).not.toContain('aarch64-unknown-linux-gnu')
  })

  it('names the arm64 sidecar candidates when the arm64 source is missing', async () => {
    const { config } = loadConfig({
      baked: shellPackage.version,
      sidecarExists: false,
      env: { DTOFFICE_LINUX_ARM64: '1' },
    })
    const message = await config.beforePack({ electronPlatformName: 'linux' }).then(
      () => '',
      (err: unknown) => (err as Error).message,
    )
    expect(message).toContain('aarch64-unknown-linux-gnu')
    expect(message).not.toContain('x86_64-unknown-linux-gnu')
  })

  it('blocks win32 packaging when xlsx-sidecar.exe is missing (x64 and arm64)', async () => {
    const { config: x64Config } = loadConfig({ baked: shellPackage.version, sidecarExists: false })
    await expect(x64Config.beforePack({ electronPlatformName: 'win32' })).rejects.toThrow(
      /win extraResources source missing:.*x86_64-pc-windows-gnu/,
    )

    const { config: arm64Config } = loadConfig({
      baked: shellPackage.version,
      sidecarExists: false,
      env: { DTOFFICE_WIN_ARM64: '1' },
    })
    await expect(arm64Config.beforePack({ electronPlatformName: 'win32' })).rejects.toThrow(
      /win extraResources source missing:.*aarch64-pc-windows-msvc/,
    )
  })

  it('blocks darwin non-universal packaging when xlsx-sidecar is missing', async () => {
    const { config } = loadConfig({ baked: shellPackage.version, sidecarExists: false })
    await expect(config.beforePack({ electronPlatformName: 'darwin' })).rejects.toThrow(
      /darwin extraResources source missing:.*xlsx-sidecar/,
    )
  })

  it('thins fat xlsx-sidecar to arm64 and re-signs ad-hoc on arm64-only darwin builds (leaving universal builds untouched)', async () => {
    const { config, execCalls } = loadConfig({
      baked: shellPackage.version,
      sidecarArchs: 'x86_64 arm64',
    })
    await config.afterPack({
      electronPlatformName: 'darwin',
      appOutDir: '/tmp/mac-arm64',
      packager: { appInfo: { productFilename: 'DTOffice' } },
    })
    expect(execCalls).toEqual([
      {
        file: 'lipo',
        args: ['-archs', '/tmp/mac-arm64/DTOffice.app/Contents/Resources/native/xlsx-sidecar'],
      },
      {
        file: 'lipo',
        args: [
          '-thin',
          'arm64',
          '/tmp/mac-arm64/DTOffice.app/Contents/Resources/native/xlsx-sidecar',
          '-output',
          '/tmp/mac-arm64/DTOffice.app/Contents/Resources/native/xlsx-sidecar.arm64',
        ],
      },
      {
        file: 'codesign',
        args: [
          '--force',
          '--sign',
          '-',
          '/tmp/mac-arm64/DTOffice.app/Contents/Resources/native/xlsx-sidecar',
        ],
      },
      {
        file: 'codesign',
        args: [
          '--verify',
          '--strict',
          '/tmp/mac-arm64/DTOffice.app/Contents/Resources/native/xlsx-sidecar',
        ],
      },
    ])

    // Universal mac builds (DTOFFICE_MAC_X64=1) must NOT run lipo -thin
    const universal = loadConfig({
      baked: shellPackage.version,
      sidecarArchs: 'x86_64 arm64',
      env: { DTOFFICE_MAC_X64: '1' },
    })
    await universal.config.afterPack({
      electronPlatformName: 'darwin',
      appOutDir: '/tmp/mac-universal',
      packager: { appInfo: { productFilename: 'DTOffice' } },
    })
    expect(universal.execCalls).toEqual([])
  })

  it('ships only module preload and renderer under Resources/modules (omitting redundant main bundles)', () => {
    const { config } = loadConfig({ baked: shellPackage.version })
    const modEntries = config.extraResources.filter((e) => e.to.startsWith('modules/'))
    for (const mod of ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html']) {
      expect(modEntries).toContainEqual({
        from: `../${mod}/out/preload`,
        to: `modules/${mod}/preload`,
      })
      expect(modEntries).toContainEqual({
        from: `../${mod}/out/renderer`,
        to: `modules/${mod}/renderer`,
      })
      expect(modEntries.some((e) => e.to === `modules/${mod}` || e.to.endsWith('/main'))).toBe(
        false,
      )
    }
  })

  it('ships only the English and Vietnamese Chromium locale packs', () => {
    const { config } = loadConfig({ baked: shellPackage.version })
    // en-US keeps en-US.pak / en.lproj (the fallback); vi keeps vi.pak / vi.lproj
    expect(config.electronLanguages).toEqual(['en-US', 'vi'])
  })

  it('narrows app.asar exclusions to electron-updater/builder-util-runtime maps & non-license docs while preserving LICENSE/NOTICE', () => {
    const { config } = loadConfig({ baked: shellPackage.version })
    const files = config.files ?? []
    expect(files[0]).toBe('out/**')

    const exclusions = files.filter((p) => p.startsWith('!'))
    expect(exclusions.length).toBe(4)
    for (const pat of exclusions) {
      expect(pat).toMatch(
        /^!\*\*\/node_modules\/(?:electron-updater|builder-util-runtime)\/\*\*\/\*\.(?:map|md)$/,
      )
    }
    expect(files).toContain('**/node_modules/electron-updater/{LICENSE,LICENCE,NOTICE}*')
    expect(files).toContain('**/node_modules/builder-util-runtime/{LICENSE,LICENCE,NOTICE}*')
  })

  it('keeps compression and dmg.format unset by default and honors opt-in env flags cleanly', () => {
    const defaults = loadConfig({ baked: shellPackage.version })
    expect(defaults.config.compression).toBeUndefined()
    expect(defaults.config.dmg?.format).toBeUndefined()

    const optedIn = loadConfig({
      baked: shellPackage.version,
      env: { DTOFFICE_BUILD_COMPRESSION: 'maximum', DTOFFICE_DMG_FORMAT: 'ULFO' },
    })
    expect(optedIn.config.compression).toBe('maximum')
    expect(optedIn.config.dmg?.format).toBe('ULFO')

    expect(() =>
      loadConfig({
        baked: shellPackage.version,
        env: { DTOFFICE_DMG_FORMAT: 'ULMO' },
      }),
    ).toThrow(/ULMO is not supported by electron-builder/i)
  })
})

describe('duplicate module assets', () => {
  it('links identical module files to the first copy and leaves different ones alone', async () => {
    const out = mkdtempSync(join(tmpdir(), 'dto-pack-'))
    try {
      const modules = join(out, 'resources', 'modules')
      const same = Buffer.alloc(80 * 1024, 7)
      const other = Buffer.alloc(80 * 1024, 9)
      for (const mod of ['docs', 'sheets', 'slides']) {
        mkdirSync(join(modules, mod, 'renderer', 'assets'), { recursive: true })
      }
      writeFileSync(join(modules, 'docs', 'renderer', 'assets', 'font.ttf'), same)
      writeFileSync(join(modules, 'sheets', 'renderer', 'assets', 'font.ttf'), same)
      writeFileSync(join(modules, 'slides', 'renderer', 'assets', 'font.ttf'), other)
      const { config } = loadConfig({ baked: shellPackage.version })
      await config.afterPack({ electronPlatformName: 'linux', appOutDir: out })
      const sheetsFont = join(modules, 'sheets', 'renderer', 'assets', 'font.ttf')
      expect(lstatSync(sheetsFont).isSymbolicLink()).toBe(true)
      expect(readlinkSync(sheetsFont)).toBe(
        join('..', '..', '..', 'docs', 'renderer', 'assets', 'font.ttf'),
      )
      expect(readFileSync(sheetsFont)).toEqual(same)
      expect(lstatSync(join(modules, 'docs', 'renderer', 'assets', 'font.ttf')).isFile()).toBe(true)
      expect(lstatSync(join(modules, 'slides', 'renderer', 'assets', 'font.ttf')).isFile()).toBe(
        true,
      )
    } finally {
      rmSync(out, { recursive: true, force: true })
    }
  })
})
