/**
 * electron-builder configuration (moved out of package.json "build" so the
 * auto-update feed URL can be injected at build time instead of living in
 * the repo).
 *
 * DTOFFICE_UPDATE_URL — public base URL of the update channel (the generic
 * provider prefix that serves latest.yml / latest-mac.yml). Required for
 * release builds; CI provides it as a repository secret and local releases
 * inject GH_TOKEN via environment variables or the OS credential store
 * (never store plaintext PATs in apps/shell/electron-builder.env).
 *
 * When the variable is unset (forks, PR smoke builds, plain local packaging)
 * the publish config is omitted: electron-builder then bakes no
 * app-update.yml into the app and in-app auto-update stays disabled.
 *
 * DTOFFICE_GA4_MEASUREMENT_ID / DTOFFICE_GA4_API_SECRET — GA4 Measurement
 * Protocol credentials for anonymous usage analytics, injected via CI secrets
 * or release environment variables. They are written into the packaged app's
 * package.json via extraMetadata and read back by src/main/analytics.ts.
 * When either is unset — every source/fork build — nothing is injected and
 * the app runs with analytics fully disabled.
 *
 * DTOFFICE_FONT_CDN_URL — base URL for the curated downloadable-font catalog.
 * Official release jobs inject it through extraMetadata so the endpoint stays
 * out of source. Without it, font download prompts/catalog entries are hidden;
 * users can still install local font files.
 */

// Buffer comes from node:buffer, not the global: this file is evaluated
// inside a vm sandbox (the packaging tests) that has no Buffer global.
const { Buffer } = require('node:buffer')
const { execFileSync } = require('node:child_process')
const { createHash } = require('node:crypto')
const {
  closeSync,
  existsSync,
  lstatSync,
  openSync,
  readdirSync,
  readFileSync,
  readSync,
  renameSync,
  rmSync,
  symlinkSync,
} = require('node:fs')
const { dirname, join, relative } = require('node:path')

function normalizeHttpsBaseUrl(name, value) {
  if (!value || !value.trim()) return null
  try {
    const url = new URL(value.trim())
    if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash) {
      throw new Error('invalid')
    }
    return `${url.origin}${url.pathname.replace(/\/+$/, '')}`
  } catch {
    throw new Error(`${name} must be an HTTPS base URL without credentials, query, or fragment`)
  }
}

const updateUrl = process.env.DTOFFICE_UPDATE_URL ?? process.env.GENOFFICE_UPDATE_URL
const ga4MeasurementId =
  process.env.DTOFFICE_GA4_MEASUREMENT_ID ?? process.env.GENOFFICE_GA4_MEASUREMENT_ID
const ga4ApiSecret = process.env.DTOFFICE_GA4_API_SECRET ?? process.env.GENOFFICE_GA4_API_SECRET
const fontCdnUrl = normalizeHttpsBaseUrl(
  'DTOFFICE_FONT_CDN_URL',
  process.env.DTOFFICE_FONT_CDN_URL ?? process.env.GENOFFICE_FONT_CDN_URL,
)

// DTOFFICE_MAC_X64=1 — opt into packaging the Intel (x64) dmg/zip alongside
// arm64. Off by default: Intel packages must only ever ship signed with the
// company certificate (planned dual-track pipeline), so the current release
// pipeline stays arm64-only and never produces a personally-signed Intel
// artifact. The downstream layout (feed archive name, DTOffice-intel.dmg
// alias) keys off which dmgs exist, so flipping this flag is the single
// switch.
const includeMacX64 = (process.env.DTOFFICE_MAC_X64 ?? process.env.GENOFFICE_MAC_X64) === '1'

// Use proper ad-hoc signing (`identity: '-'`) when no Apple Developer ID /
// notarization credentials are present so Electron's bare linker-signed stub
// gets a valid `_CodeSignature/CodeResources` seal. Keep hardenedRuntime off
// in ad-hoc mode (no Team ID -> dyld library validation would reject Electron
// Framework on launch).
const hasMacDeveloperIdSigning =
  process.env.CSC_IDENTITY_AUTO_DISCOVERY !== 'false' &&
  Boolean(
    process.env.CSC_LINK ||
    process.env.CSC_NAME ||
    process.env.APPLE_KEYCHAIN_PROFILE ||
    (process.env.APPLE_ID &&
      process.env.APPLE_APP_SPECIFIC_PASSWORD &&
      process.env.APPLE_TEAM_ID) ||
    (process.env.DTOFFICE_REQUIRE_APP_CODESIGN ?? process.env.GENOFFICE_REQUIRE_APP_CODESIGN) ===
      '1',
  )

// DTOFFICE_WIN_ARM64=1 — package the Windows ARM64 installer instead of x64.
// CI runs it as a second electron-builder pass (own BUILD_DIR) after the
// unchanged x64 pass, so the two never share an output dir or a sidecar path:
// the sidecar comes from the matching cargo target dir and is checked to
// exist at beforePack because electron-builder exits 0 on a missing
// extraResources source (Sheets would ship dead on every ARM install).
const winArm64 = (process.env.DTOFFICE_WIN_ARM64 ?? process.env.GENOFFICE_WIN_ARM64) === '1'
// 7-Zip packs ARM64 executables with its ARM64 branch filter, which the NSIS
// install-time extractor (Nsis7z) cannot decode: it silently skips
// DTOffice.exe and every dll (electron-builder#9983). BCJ it can decode.
if (winArm64 && !process.env.ELECTRON_BUILDER_7Z_FILTER) {
  process.env.ELECTRON_BUILDER_7Z_FILTER = 'BCJ'
}
const winArch = winArm64 ? 'arm64' : 'x64'
const winSidecarTarget = winArm64 ? 'aarch64-pc-windows-msvc' : 'x86_64-pc-windows-gnu'
// Where the release pipeline puts the sidecar: an explicit cross-compilation
// triple (CI builds it that way). A Windows contributor's plain
// `npm run build:all` instead leaves it in cargo's host-native target/release
// (MSVC, statically linked per native/xlsx-engine/.cargo/config.toml), so that
// output is accepted too — but only when the host arch really matches the
// packaged one: an x64 host build must never be shipped inside an arm64
// installer, which has to come from a cross build.
const winSidecarCandidates = [
  `../sheets/native/xlsx-engine/target/${winSidecarTarget}/release/xlsx-sidecar.exe`,
  ...(process.platform === 'win32' && (process.arch === 'arm64') === winArm64
    ? ['../sheets/native/xlsx-engine/target/release/xlsx-sidecar.exe']
    : []),
]
const WIN_SIDECAR =
  winSidecarCandidates.find((rel) => existsSync(join(__dirname, rel))) ?? winSidecarCandidates[0]

// DTOFFICE_LINUX_ARM64=1 — package the arm64 Linux artifacts instead of x64.
// Config support only: no CI job runs a second Linux pass yet, and whether
// Linux arm64 joins the release matrix is decided on the maintainers' side.
// With the flag set the AppImage/deb/rpm targets switch to arm64, and the
// sidecar has to be an aarch64 build — cargo's host-native target/release when
// the build host is arm64 Linux itself (a native ubuntu-arm64 runner needs no
// cross toolchain), or an explicit cross-compilation triple otherwise.
// beforePack checks the ELF machine type either way, because
// electron-builder exits 0 on a missing/odd extraResources source and would
// otherwise ship Sheets dead on every install.
const linuxArm64 = (process.env.DTOFFICE_LINUX_ARM64 ?? process.env.GENOFFICE_LINUX_ARM64) === '1'
const linuxSidecarTarget = linuxArm64 ? 'aarch64-unknown-linux-gnu' : 'x86_64-unknown-linux-gnu'
// Mirrors the Windows candidate list above: the explicit triple first, then
// cargo's plain host-native output — but only when the host really is the
// packaged architecture, so an arm64 host can never hand its native sidecar
// to an x64 package (and the other way round). The x64 pass therefore keeps
// the historical host-native source on an x64 Linux host.
const linuxSidecarCandidates = [
  `../sheets/native/xlsx-engine/target/${linuxSidecarTarget}/release/xlsx-sidecar`,
  ...(process.platform === 'linux' && (process.arch === 'arm64') === linuxArm64
    ? ['../sheets/native/xlsx-engine/target/release/xlsx-sidecar']
    : []),
]
const LINUX_SIDECAR =
  linuxSidecarCandidates.find((rel) => existsSync(join(__dirname, rel))) ??
  linuxSidecarCandidates[0]

function assertExtraResourceSources() {
  for (const rel of [
    '../../LICENSE',
    '../../NOTICE',
    '../../LICENSE-UNICODE.txt',
    '../../node_modules/electron/dist/LICENSES.chromium.html',
    '../../node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
    '../../node_modules/harfbuzzjs/dist/harfbuzz-subset.wasm',
  ]) {
    if (!existsSync(join(__dirname, rel))) {
      throw new Error(
        `electron-builder extraResources source missing: ${rel} (npm hoisting changed?)`,
      )
    }
  }
}

/** ELF e_machine check (little-endian header): refuse a sidecar whose
 *  architecture does not match the package being built. 0x3E = EM_X86_64,
 *  0xB7 = EM_AARCH64. */
function assertLinuxSidecarArch(sidecarPath, wantArm64) {
  const fd = openSync(sidecarPath, 'r')
  try {
    const header = Buffer.alloc(20)
    if (
      readSync(fd, header, 0, 20, 0) < 20 ||
      header.subarray(0, 4).toString('latin1') !== '\x7fELF'
    ) {
      throw new Error(`not an ELF binary: ${sidecarPath}`)
    }
    const machine = header.readUInt16LE(18)
    const got = machine === 0xb7 ? 'aarch64' : machine === 0x3e ? 'x86_64' : `e_machine=${machine}`
    const want = wantArm64 ? 'aarch64' : 'x86_64'
    if (got !== want) {
      throw new Error(
        `linux sidecar is ${got} but this package ships ${want}: ${sidecarPath} — ` +
          (wantArm64
            ? 'cross-build it (cargo zigbuild --target aarch64-unknown-linux-gnu) or build natively on an arm64 host'
            : 'rebuild it for x64'),
      )
    }
  } finally {
    closeSync(fd)
  }
}

// macOS local-OCR helper (scanned-page text recovery): a swiftc output, not
// an npm artifact — compiled here on demand so CI runners and fresh checkouts
// need no manual step. Universal (arm64 + x86_64) when both targets compile,
// host-arch otherwise; mac installers must not silently ship without it.
const VISION_OCR_HELPER = '../../packages/pdf2docx/ocr-helper/vision-ocr'

// Compile the helper. universalOnly=true has NO host-arch fallback: dual-arch
// packaging must fail loudly rather than ship a host-arch binary to both dmgs.
function compileVisionOcr({ universalOnly } = { universalOnly: false }) {
  const src = join(__dirname, `${VISION_OCR_HELPER}.swift`)
  const out = join(__dirname, VISION_OCR_HELPER)
  try {
    try {
      const slices = ['arm64', 'x86_64'].map((arch) => {
        const slice = `${out}.${arch}`
        execFileSync('swiftc', ['-O', src, '-target', `${arch}-apple-macos12`, '-o', slice], {
          stdio: 'inherit',
        })
        return slice
      })
      execFileSync('lipo', ['-create', ...slices, '-output', out], { stdio: 'inherit' })
      for (const slice of slices) rmSync(slice, { force: true })
    } catch (err) {
      if (universalOnly) throw err
      // cross-target SDK unavailable — a host-arch helper still serves this build
      execFileSync('swiftc', ['-O', src, '-o', out], { stdio: 'inherit' })
    }
  } catch (err) {
    throw new Error(`vision-ocr helper compile failed: ${err}`, { cause: err })
  }
}

const WIN_OCR_HELPER = '../../packages/pdf2docx/ocr-helper/win-ocr.exe'

function ensurePlatformHelpers(electronPlatformName) {
  if (
    electronPlatformName === 'darwin' &&
    process.platform === 'darwin' &&
    !existsSync(join(__dirname, VISION_OCR_HELPER))
  ) {
    compileVisionOcr()
  }
  if (
    electronPlatformName === 'win32' &&
    process.platform === 'win32' &&
    !existsSync(join(__dirname, WIN_OCR_HELPER))
  ) {
    try {
      execFileSync(
        process.execPath,
        [join(__dirname, '../../packages/pdf2docx/ocr-helper/build-win.mjs')],
        { stdio: 'inherit' },
      )
    } catch (err) {
      throw new Error(`win-ocr helper compile failed: ${err}`, { cause: err })
    }
  }
}

// Dual-arch packs share one extraResources path, so the shipped helper must be
// a lipo fat binary. A stale host-arch build (dev path above) is rebuilt in
// place; if a universal build cannot be produced, packaging aborts — otherwise
// the other arch's OCR silently fails and every scanned page ships as bitmap.
function assertUniversalVisionOcr() {
  const helper = join(__dirname, VISION_OCR_HELPER)
  const wanted = ['x86_64', 'arm64']
  const archsOf = () =>
    existsSync(helper)
      ? execFileSync('lipo', ['-archs', helper], { encoding: 'utf8' }).trim().split(/\s+/)
      : []
  if (!wanted.every((w) => archsOf().includes(w))) {
    rmSync(helper, { force: true })
    compileVisionOcr({ universalOnly: true })
  }
  const archs = archsOf()
  for (const want of wanted) {
    if (!archs.includes(want)) {
      throw new Error(
        `vision-ocr helper is [${archs.join(', ')}] but both mac arch packages ship it`,
      )
    }
  }
}

// The module trees are electron-vite outputs produced by build:all; a missing
// one means that module's build did not run or failed. electron-builder only
// logs "file source doesn't exist" for an absent extraResources source and
// still exits 0, so without this the installer launches normally and is simply
// missing that editor — it surfaces only when a user opens the tab.
//
// Runs from the beforePack hook, not at module load: gen-third-party-notices
// requires this config to read extraResources, and the dist:* scripts run
// notices before build:all, when the out dirs legitimately don't exist yet.
// When the mac build packages BOTH arches (DTOFFICE_MAC_X64=1) its
// extraResources entry is a single path shared by the two packs, so the
// sidecar there must be a lipo fat binary — a host-arch-only build (the plain
// `native:build` dev path) would silently ship an arm64 sidecar inside the
// Intel dmg, where every workbook open fails. Runs from beforePack, dual-arch
// mac packs only.
function assertUniversalSidecar() {
  const sidecar = join(__dirname, '../sheets/native/xlsx-engine/target/release/xlsx-sidecar')
  if (!existsSync(sidecar)) {
    throw new Error(
      `mac extraResources source missing: ${sidecar} (run "npm run native:build:universal -w @dtoffice/sheets" first)`,
    )
  }
  const archs = execFileSync('lipo', ['-archs', sidecar], { encoding: 'utf8' }).trim().split(/\s+/)
  for (const want of ['x86_64', 'arm64']) {
    if (!archs.includes(want)) {
      throw new Error(
        `xlsx-sidecar is [${archs.join(', ')}] but both mac arch packages ship it — ` +
          'run "npm run native:build:universal -w @dtoffice/sheets" before packaging mac',
      )
    }
  }
}

function assertModuleTreesPresent() {
  for (const rel of [
    '../docs/out/preload',
    '../docs/out/renderer',
    '../sheets/out/preload',
    '../sheets/out/renderer',
    '../slides/out/preload',
    '../slides/out/renderer',
    '../pdf/out/preload',
    '../pdf/out/renderer',
    '../markdown/out/preload',
    '../markdown/out/renderer',
    '../html/out/preload',
    '../html/out/renderer',
    '../../packages/cli/dist/dtoffice.cjs',
    '../../packages/cli/dist/node_modules/jsdom',
    // the packaged app's .hwp import reads rhwp from the command line's copy
    // (packages/hwp2docx/src/hwp.ts), so it must be there
    '../../packages/cli/dist/node_modules/@rhwp/core/rhwp_bg.wasm',
  ]) {
    if (!existsSync(join(__dirname, rel))) {
      throw new Error(
        `electron-builder extraResources source missing: ${rel} (run npm run build:all first)`,
      )
    }
  }
}

const CLI_BUNDLE_REL = '../../packages/cli/dist/dtoffice.cjs'
const CLI_BUILD_REL = '../../packages/cli/build.mjs'
const CLI_VERSION_ENV = 'DTOFFICE_APP_VERSION'
const CLI_VERSION_BANNER = /^const __cliAppVersion = ("(?:[^"\\]|\\.)*");$/m

/**
 * The version the packaged app reports: CI's -c.extraMetadata.version deep-merges
 * into the block below, and without it electron-builder ships apps/shell/package.json.
 */
function packagedAppVersion() {
  const injected = config.extraMetadata && config.extraMetadata.version
  if (typeof injected === 'string' && injected.trim()) return injected.trim()
  return require('./package.json').version
}

function bundledCliVersion(bundlePath) {
  const baked = CLI_VERSION_BANNER.exec(readFileSync(bundlePath, 'utf-8'))
  if (!baked) return null
  try {
    return JSON.parse(baked[1])
  } catch {
    return null
  }
}

/**
 * `dtoffice --version` is baked into the CLI bundle, which is built before
 * electron-builder runs and therefore before a release version is known. Rebuild
 * it here with the app version whenever the two disagree, so the packaged
 * command line can never answer with the workspace CLI version.
 */
function ensureCliBundleCarriesAppVersion() {
  const bundlePath = join(__dirname, CLI_BUNDLE_REL)
  const appVersion = packagedAppVersion()
  if (bundledCliVersion(bundlePath) === appVersion) return
  execFileSync(process.execPath, [join(__dirname, CLI_BUILD_REL)], {
    stdio: 'inherit',
    env: { ...process.env, [CLI_VERSION_ENV]: appVersion },
  })
  const baked = bundledCliVersion(bundlePath)
  if (baked !== appVersion) {
    throw new Error(
      `packaged dtoffice CLI reports ${baked ?? 'no version'} but the app ships ${appVersion} ` +
        `(rebuild it with ${CLI_VERSION_ENV}=${appVersion})`,
    )
  }
}

// Bundles at least this big are rewritten to one-byte text before packing
// (tools/one-byte-js.cjs explains why). Smaller files, such as the per-language
// string chunks, would grow on disk by more than they save in memory. The shell's
// own main process is left alone: measured on a packed build, its memory did not
// go down (it went up a few MB), while each Docs window used about 10 MB less and
// the dtoffice command line (the MCP server Claude talks to) about 20 MB less.
const ONE_BYTE_MIN_BYTES = 512 * 1024
const ONE_BYTE_ROOTS = [
  'out/preload',
  'out/renderer',
  ...['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html'].flatMap((mod) => [
    `../${mod}/out/preload`,
    `../${mod}/out/renderer`,
  ]),
  CLI_BUNDLE_REL,
]

function listScripts(path) {
  let stat
  try {
    stat = lstatSync(path)
  } catch {
    return []
  }
  if (stat.isFile()) return /\.(c|m)?js$/.test(path) ? [path] : []
  if (!stat.isDirectory()) return []
  return readdirSync(path)
    .sort()
    .flatMap((name) => listScripts(join(path, name)))
}

/**
 * Rewrites the big shipped bundles in place so V8 can hold their source one
 * byte per character. Runs on every pack; a file already rewritten is skipped,
 * so the second pass of a dual-arch pack does nothing.
 * DTOFFICE_KEEP_WIDE_BUNDLES=1 skips it, to compare memory with and without.
 */
function makeShippedBundlesOneByte() {
  if (process.env.DTOFFICE_KEEP_WIDE_BUNDLES === '1') return
  const { makeFileOneByte } = require(join(__dirname, '../../tools/one-byte-js.cjs'))
  let grew = 0
  let count = 0
  for (const root of ONE_BYTE_ROOTS) {
    const full = join(__dirname, root)
    if (!existsSync(full)) continue
    for (const file of listScripts(full)) {
      if (lstatSync(file).size < ONE_BYTE_MIN_BYTES) continue
      const done = makeFileOneByte(file)
      if (!done) continue
      count++
      grew += done.after - done.before
      if (done.wideAfter > 0) {
        console.log(`  • ${relative(__dirname, file)} keeps ${done.wideAfter} wide characters`)
      }
    }
  }
  if (count > 0) {
    console.log(`  • one-byte bundles files=${count} grew=${(grew / 1024 / 1024).toFixed(1)} MB`)
  }
}

const NOTICE_PATH = join(__dirname, 'build/THIRD-PARTY-NOTICES.txt')
const PDFIUM_NOTICE_TERMS = ['@embedpdf/pdfium', 'Copyright 2014 PDFium Authors', 'Apache License']

function hasValidThirdPartyNotice() {
  if (!existsSync(NOTICE_PATH)) return false
  try {
    const text = readFileSync(NOTICE_PATH, 'utf8')
    return PDFIUM_NOTICE_TERMS.every((term) => text.includes(term))
  } catch {
    return false
  }
}

function ensureThirdPartyNotices() {
  if (!hasValidThirdPartyNotice()) {
    execFileSync(process.execPath, [join(__dirname, '../../tools/gen-third-party-notices.mjs')], {
      stdio: 'inherit',
    })
  }
  if (!hasValidThirdPartyNotice()) {
    throw new Error('third-party notice missing PDFium redistribution terms')
  }
}

/** @type {import('electron-builder').Configuration} */
// NSIS makes every declared ProgId the extension's default opener; for the
// office types that is the point, for plain text/JSON and the legacy Word
// 97-2003 .doc/.dot it would hijack the system editor, so Windows leaves those
// out (mac/Linux still declare them for Open With). DTOffice opens .doc/.dot
// through its own Open dialog on every platform.
const WIN_OPEN_WITH_ONLY_EXTS = new Set(['txt', 'json', 'doc', 'dot'])
const FILE_ASSOCIATIONS = [
  {
    ext: 'docx',
    name: 'Word Document',
    description: 'Word Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  {
    // import-only: opens as a converted .docx copy, DTOffice never writes .doc
    ext: 'doc',
    name: 'Word 97-2003 Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/msword',
  },
  {
    // import-only: the template opens as a converted .docx copy
    ext: 'dot',
    name: 'Word 97-2003 Template',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/msword',
  },
  {
    ext: 'xlsx',
    name: 'Excel Workbook',
    description: 'Excel Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  {
    ext: 'xlsm',
    name: 'Excel Macro-Enabled Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  },
  {
    ext: 'pptx',
    name: 'PowerPoint Presentation',
    description: 'PowerPoint Presentation',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  {
    ext: 'xls',
    name: 'Excel 97-2003 Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.ms-excel',
  },
  {
    ext: 'csv',
    name: 'CSV Document',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'text/csv',
  },
  {
    // opens as a converted copy and saves as .xlsx (genoffice#1146)
    ext: 'tsv',
    name: 'TSV Document',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'text/tab-separated-values',
  },
  {
    // import-only: opens as a converted .xlsx copy, DTOffice never writes ODF
    ext: 'ods',
    name: 'OpenDocument Spreadsheet',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.oasis.opendocument.spreadsheet',
  },
  {
    ext: 'ots',
    name: 'OpenDocument Spreadsheet Template',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.oasis.opendocument.spreadsheet-template',
  },
  {
    // import-only: opens as a converted .docx copy, DTOffice never writes ODF
    ext: 'odt',
    name: 'OpenDocument Text',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.oasis.opendocument.text',
  },
  {
    ext: 'ott',
    name: 'OpenDocument Text Template',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.oasis.opendocument.text-template',
  },
  {
    // import-only: opens as a converted .docx copy, DTOffice never writes HWPX
    ext: 'hwpx',
    name: 'Hancom HWPX Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/hwp+zip',
  },
  {
    // import-only, like .hwpx: HWP binaries are read through rhwp into HWPX first
    ext: 'hwp',
    name: 'Hancom HWP Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/x-hwp',
  },
  {
    // import-only: opens as a converted .pptx copy, DTOffice never writes ODF
    ext: 'odp',
    name: 'OpenDocument Presentation',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.oasis.opendocument.presentation',
  },
  {
    ext: 'otp',
    name: 'OpenDocument Presentation Template',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.oasis.opendocument.presentation-template',
  },
  {
    ext: 'pdf',
    name: 'PDF Document',
    role: 'Editor',
    icon: 'pdf',
    mimeType: 'application/pdf',
  },
  {
    ext: 'md',
    name: 'Markdown Document',
    role: 'Editor',
    icon: 'md',
    mimeType: 'text/markdown',
  },
  {
    ext: 'markdown',
    name: 'Markdown Document',
    role: 'Editor',
    icon: 'md',
    mimeType: 'text/markdown',
  },
  {
    ext: 'txt',
    name: 'Text Document',
    description: 'Text Document',
    role: 'Editor',
    icon: 'txt',
    mimeType: 'text/plain',
  },
  {
    ext: 'json',
    name: 'JSON Document',
    description: 'JSON Document',
    role: 'Editor',
    icon: 'json',
    mimeType: 'application/json',
  },
  {
    ext: 'html',
    name: 'HTML Document',
    role: 'Editor',
    icon: 'html',
    mimeType: 'text/html',
  },
  {
    ext: 'htm',
    name: 'HTML Document',
    role: 'Editor',
    icon: 'html',
    mimeType: 'text/html',
  },
]

// Chromium .pak and macOS .lproj locale folders shipped with the app: English and Vietnamese
// only. These packs carry Chromium's and macOS's own built-in strings (the spellcheck items of
// the context menu, a few native dialogs), not DTOffice's UI: packages/i18n keeps all its UI
// languages and the shell picks one from app.getPreferredSystemLanguages(), because
// app.getLocale() only reports locales whose pack ships. With any other UI language those few
// built-in strings show in English. Dropping the other packs saves ~17 MB installed.
// `en-US` (`en.lproj`) is always kept as the fallback.
const ELECTRON_LANGUAGES = ['en-US', 'vi']

const VALID_BUILD_COMPRESSIONS = ['store', 'normal', 'maximum']
const VALID_DMG_FORMATS = ['UDRW', 'UDRO', 'UDCO', 'UDZO', 'UDBZ', 'ULFO']

const config = {
  // Preserve signed-update, NSIS and OS association identity.
  appId: 'com.genoffice.app',
  productName: 'DTOffice',
  copyright:
    'Copyright © 2026 Van Loi Nguyen. Based on GenOffice, Copyright 2026 Mainfunc, Inc. Licensed under the Apache License 2.0.',
  icon: 'build/dt-office.png',
  // Resolved from the installed electron package so dependency bumps can
  // never leave a stale hard-coded pin behind (packaging would silently ship
  // the old runtime).
  electronVersion: require('electron/package.json').version,
  electronLanguages: ELECTRON_LANGUAGES,
  directories: {
    output: process.env.BUILD_DIR || 'release',
  },
  // Exclude source maps and non-license markdown strictly from updater runtime
  // packages inside app.asar while always preserving LICENSE/LICENCE/NOTICE files.
  files: [
    'out/**',
    '!**/node_modules/electron-updater/**/*.map',
    '!**/node_modules/builder-util-runtime/**/*.map',
    '!**/node_modules/electron-updater/**/*.md',
    '!**/node_modules/builder-util-runtime/**/*.md',
    '**/node_modules/electron-updater/{LICENSE,LICENCE,NOTICE}*',
    '**/node_modules/builder-util-runtime/{LICENSE,LICENCE,NOTICE}*',
  ],
  extraResources: [
    {
      from: 'build/dt-office.png',
      to: 'icon.png',
    },
    {
      from: '../../LICENSE',
      to: 'LICENSE',
    },
    {
      from: '../../NOTICE',
      to: 'NOTICE',
    },
    {
      from: '../../LICENSE-UNICODE.txt',
      to: 'LICENSE-UNICODE.txt',
    },
    {
      from: 'build/THIRD-PARTY-NOTICES.txt',
      to: 'THIRD-PARTY-NOTICES.txt',
    },
    {
      from: '../../node_modules/electron/dist/LICENSES.chromium.html',
      to: 'LICENSES.chromium.html',
    },
    // Only preload + renderer are loaded from Resources/modules/* at runtime
    // (main processes for every module are already bundled inside app.asar/out/main).
    ...['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html'].flatMap((mod) => [
      { from: `../${mod}/out/preload`, to: `modules/${mod}/preload` },
      { from: `../${mod}/out/renderer`, to: `modules/${mod}/renderer` },
    ]),
    // PDF text editing engines: the bundled main resolves these under
    // Resources/wasm when node_modules is absent (apps/pdf/src/main/wasm-path.ts)
    {
      from: '../../node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
      to: 'wasm/pdfium.wasm',
    },
    {
      from: '../../node_modules/harfbuzzjs/dist/harfbuzz-subset.wasm',
      to: 'wasm/hb-subset.wasm',
    },
    // .hwp import (packages/hwp2docx/src/hwp.ts) reads rhwp_bg.wasm from the command
    // line's own copy under Resources/cli/node_modules/@rhwp/core, so it ships once.
    // dtoffice command line: runs on the app binary with ELECTRON_RUN_AS_NODE,
    // so the RunAsNode fuse must stay enabled.
    // Layout (Resources/cli next to wasm/, native/, ocr/) is what
    // packages/cli/src/resources.ts expects.
    {
      from: '../../packages/cli/dist/dtoffice.cjs',
      to: 'cli/dtoffice.cjs',
    },
    {
      from: '../../packages/cli/bin/dtoffice',
      to: 'cli/dtoffice',
    },
    {
      from: '../../packages/cli/bin/dtoffice.cmd',
      to: 'cli/dtoffice.cmd',
    },
    {
      from: '../../packages/cli/bin/genoffice',
      to: 'cli/genoffice',
    },
    {
      from: '../../packages/cli/bin/genoffice.cmd',
      to: 'cli/genoffice.cmd',
    },
    // Prior Windows MCP configs invoke the old JS path directly through Electron.
    {
      from: '../../packages/cli/bin/genoffice.cjs',
      to: 'cli/genoffice.cjs',
    },
    // the CLI's version (Settings → Integrations shows it) and the agent skill
    // the same pane installs into Claude Code / Codex / …; bytes identical to the repo file
    {
      from: '../../packages/cli/package.json',
      to: 'cli/package.json',
    },
    {
      from: '../../skills/dtoffice/SKILL.md',
      to: 'cli/skills/dtoffice/SKILL.md',
    },
    {
      from: '../../skills/recommended',
      to: 'cli/skills/recommended',
    },
    // runtime deps the dtoffice bundle leaves external (jsdom for the Word/Markdown
    // paths); collected by packages/cli/collect-deps.mjs during its build
    {
      from: '../../packages/cli/dist/node_modules',
      to: 'cli/node_modules',
    },
  ],
  // `mimeType` is read only by the Linux target, where it becomes the
  // desktop entry's MimeType= list; associations without it are dropped
  // there. macOS and Windows ignore the field and key off `ext`.
  //
  // `icon` is extension-less on purpose: electron-builder resolves it against
  // build/ as <icon>.icns for the mac CFBundleDocumentTypes entry and
  // <icon>.ico for the NSIS DefaultIcon registry value. Without it both
  // platforms fall back to the app icon, so every associated file shows the
  // bare DTOffice logo instead of a per-type document icon. The icns/ico
  // pairs are generated from the shell renderer's file-type tiles by
  // tools/gen-file-association-icons.mjs.
  fileAssociations: FILE_ASSOCIATIONS,
  npmRebuild: false,
  mac: {
    icon: 'build/dt-office.icns',
    // Two separate arch packages (NOT universal): arm64 keeps the exact
    // artifact names and update-feed entries it always had, x64 (opt-in via
    // DTOFFICE_MAC_X64=1, see includeMacX64 above) adds Intel support with
    // electron-builder's default arch-less names (DTOffice-<v>.dmg /
    // DTOffice-<v>-mac.zip). Both zips land in one latest-mac.yml and
    // electron-updater picks by process.arch. Dual-arch packs ship the same
    // lipo fat xlsx-sidecar (see assertUniversalSidecar above).
    target: [
      { target: 'dmg', arch: includeMacX64 ? ['arm64', 'x64'] : ['arm64'] },
      { target: 'zip', arch: includeMacX64 ? ['arm64', 'x64'] : ['arm64'] },
    ],
    category: 'public.app-category.productivity',
    ...(hasMacDeveloperIdSigning
      ? { hardenedRuntime: true, notarize: true }
      : {
          identity: '-',
          hardenedRuntime: false,
          timestamp: 'none',
          notarize: false,
        }),
    gatekeeperAssess: false,
    entitlements: 'build/entitlements.mac.plist',
    entitlementsInherit: 'build/entitlements.mac.plist',
    // Slides' Slide Show > Record: the hardened runtime refuses the microphone without the
    // audio-input entitlement, and macOS asks for it with this text
    extendInfo: {
      CFBundleDisplayName: 'DTOffice',
      CFBundleName: 'DTOffice',
      NSHumanReadableCopyright:
        'Copyright © 2026 Van Loi Nguyen. Based on GenOffice, Copyright 2026 Mainfunc, Inc. Licensed under the Apache License 2.0.',
      NSMicrophoneUsageDescription: 'DTOffice records your narration when you record a slide show.',
      NSDownloadsFolderUsageDescription:
        'DTOffice needs access to your Downloads folder to open and save documents.',
      NSDocumentsFolderUsageDescription:
        'DTOffice needs access to your Documents folder to open and save documents.',
      NSDesktopFolderUsageDescription:
        'DTOffice needs access to your Desktop folder to open and save documents.',
    },
    extraResources: [
      {
        from: '../sheets/native/xlsx-engine/target/release/xlsx-sidecar',
        to: 'native/xlsx-sidecar',
      },
      {
        from: '../../packages/pdf2docx/ocr-helper/vision-ocr',
        to: 'ocr/vision-ocr',
      },
    ],
  },
  win: {
    icon: 'build/dt-office.ico',
    target: [
      {
        target: 'nsis',
        arch: [winArch],
      },
    ],
    fileAssociations: FILE_ASSOCIATIONS.filter((a) => !WIN_OPEN_WITH_ONLY_EXTS.has(a.ext)),
    extraResources: [
      {
        from: WIN_SIDECAR,
        to: 'native/xlsx-sidecar.exe',
      },
      {
        from: '../../packages/pdf2docx/ocr-helper/win-ocr.exe',
        to: 'ocr/win-ocr.exe',
      },
      {
        from: 'build/shell-new',
        to: 'shell-new',
        filter: ['*.docx', '*.xlsx', '*.pptx'],
      },
    ],
  },
  // Unlike win (which cross-compiles the sidecar to an explicit target
  // triple), linux takes it from cargo's host-native target/release/ — the
  // same source mac uses. So no `arch` is pinned here beyond the flag below:
  // electron-builder defaults to the build host's architecture, which is the
  // only one the sidecar was actually built for — and DTOFFICE_LINUX_ARM64=1
  // switches every target to arm64, where the sidecar must come from a native
  // arm64 host or an explicit cross build (see linuxSidecarCandidates and the
  // ELF check). That flag is config support only: no second Linux pass runs
  // anywhere yet, so the arm64 artifacts are not produced by this repo.
  linux: {
    // AppImage (self-contained, any distro) + deb (apt install, pulls in the
    // GTK/NSS runtime deps) + rpm (dnf/zypper install on Fedora / RHEL /
    // openSUSE). Default artifact names are kept on purpose —
    // DTOffice-<v>.AppImage / genoffice_<v>_amd64.deb — because the public
    // README download links and the already-published linux-v0.5.149 release
    // use them. The arm64 targets reuse the ${arch}-templated deb/rpm names
    // (genoffice_<v>_arm64.deb).
    target: [
      { target: 'AppImage', arch: [linuxArm64 ? 'arm64' : 'x64'] },
      { target: 'deb', arch: [linuxArm64 ? 'arm64' : 'x64'] },
      { target: 'rpm', arch: [linuxArm64 ? 'arm64' : 'x64'] },
    ],
    // deb control metadata; values match the manually published 0.5.149 deb
    // so apt sees the new packages as the same lineage. Homepage comes from
    // package.json "homepage"; the Package field is pinned in the deb block
    // below (packageName is a per-target option, rejected here by the schema).
    maintainer: 'Van Loi Nguyen <dtoffice1921@gmail.com>',
    vendor: 'Van Loi Nguyen <dtoffice1921@gmail.com>',
    description:
      'Unified DTOffice shell: one app hosting the docs and sheets modules behind a home/launcher window. Based on GenOffice by Mainfunc, Inc.',
    category: 'Office',
    // Icon SET directory, not the single 1024px png: electron-builder does
    // not resize a lone png, so deb/rpm would install only
    // hicolor/1024x1024/apps/genoffice.png — a size absent from the hicolor
    // theme index, leaving GNOME/KDE launchers on the generic fallback icon
    // (genspark-ai/genoffice#90). The set ships every standard raster size.
    icon: 'build/icons',
    // mac and win name the binary from productName; linux instead derives it
    // from package.json "name", and "@dtoffice/shell" sanitizes to the
    // invalid "@genofficeshell". Setting it explicitly also makes the
    // generated genoffice.desktop match the WM_CLASS Electron reports (it
    // takes that from the executable basename), so the running window links
    // back to its launcher entry.
    executableName: 'genoffice',
    // Electron takes its X11 app_id from package.json "desktopName"
    // (genoffice.desktop); syncDesktopName makes electron-builder name the
    // .desktop file and its StartupWMClass from the same value. Without it
    // StartupWMClass falls back to productName ("DTOffice"), which does not
    // match the "genoffice" WM_CLASS the window actually reports — and X11
    // compares case-sensitively, so the taskbar shows an unlinked window.
    syncDesktopName: true,
    extraResources: [
      {
        from: LINUX_SIDECAR,
        to: 'native/xlsx-sidecar',
      },
      // Same blank templates the Windows installer registers for Explorer's
      // "New" menu. The deb/rpm post-install step copies them into
      // /usr/share/templates, which KDE Plasma's Dolphin "Create New" menu
      // scans (genoffice#2384). AppImage gets the payload too but runs no
      // install script, so it adds no templates.
      {
        from: 'build/shell-new',
        to: 'shell-new',
        filter: ['*.docx', '*.xlsx', '*.pptx'],
      },
    ],
  },
  // Same "@dtoffice/shell" problem as executableName above: the default deb
  // artifact name derives from package.json "name", and the scope's "/" makes
  // fpm treat "@dtoffice" as a directory. Spell the published name out
  // (genoffice_<version>_amd64.deb, matching the linux-v0.5.149 release).
  // packageName pins the control Package field to the same value the 0.5.149
  // deb shipped with — apt treats a different Package name as an unrelated
  // install, breaking upgrades. Without it, fpm receives productName
  // "DTOffice" and only happens to downcase it to the right value.
  deb: {
    artifactName: 'genoffice_${version}_${arch}.deb',
    packageName: 'genoffice',
    // expose the dtoffice command line shipped inside the app
    afterInstall: 'build/linux-after-install.sh',
    afterRemove: 'build/linux-after-remove.sh',
  },
  // Same "@dtoffice/shell" naming problem as deb: spell the artifact name
  // out (${arch} expands to the rpm arch string, x86_64) and pin the rpm
  // Package name so dnf/zypper treat successive releases as upgrades of the
  // same package. Like deb, rpm installs run no in-app updater — users
  // upgrade with `dnf install ./<new>.rpm`. Packaging needs rpmbuild on the
  // build host (the `rpm` apt package on Ubuntu; CI installs it).
  //
  // publish: null (explicit) keeps the rpm out of the electron-updater feed
  // and off the CDN entirely: the rpm is a GitHub-Release download only, so
  // latest-linux.yml keeps listing exactly what the CDN pipeline uploads
  // (AppImage + deb) and the promote workflow needs no rpm alias.
  rpm: {
    artifactName: 'genoffice-${version}.${arch}.rpm',
    packageName: 'genoffice',
    publish: null,
    afterInstall: 'build/linux-after-install.sh',
    afterRemove: 'build/linux-after-remove.sh',
    // rpmbuild links every packaged ELF file into /usr/lib/.build-id/<hash>.
    // Two Electron apps built on the same Electron release ship identical
    // binaries, so the links are identical too and dnf refuses the install
    // with a file conflict against the other app (genoffice#1145). The links exist only
    // to locate detached debuginfo, which this package does not ship, so turn
    // them off. rpm-level `fpm` (not linux-level) keeps it away from the deb.
    fpm: ['--rpm-rpmbuild-define=_build_id_links none'],
  },
  nsis: {
    oneClick: false,
    allowToChangeInstallationDirectory: true,
  },
  beforePack: async (context) => {
    ensurePlatformHelpers(context.electronPlatformName)
    assertExtraResourceSources()
    ensureThirdPartyNotices()
    assertModuleTreesPresent()
    ensureCliBundleCarriesAppVersion()
    makeShippedBundlesOneByte()
    if (context.electronPlatformName === 'darwin') {
      if (includeMacX64) {
        assertUniversalSidecar()
        assertUniversalVisionOcr()
      } else {
        const macSidecar = join(
          __dirname,
          '../sheets/native/xlsx-engine/target/release/xlsx-sidecar',
        )
        if (!existsSync(macSidecar)) {
          throw new Error(
            `darwin extraResources source missing: ${macSidecar} (run "npm run native:build -w @dtoffice/sheets" with Rust/cargo installed)`,
          )
        }
      }
    }
    if (context.electronPlatformName === 'win32' && !existsSync(join(__dirname, WIN_SIDECAR))) {
      throw new Error(
        `win extraResources source missing: ${winSidecarCandidates.join(' or ')} ` +
          `(run "npm run native:build -w @dtoffice/sheets", or cargo build --target ${winSidecarTarget})`,
      )
    }
    if (context.electronPlatformName === 'win32' && !existsSync(join(__dirname, WIN_OCR_HELPER))) {
      throw new Error(
        `win extraResources source missing: ${WIN_OCR_HELPER} ` +
          '(run "node packages/pdf2docx/ocr-helper/build-win.mjs" on Windows)',
      )
    }
    if (context.electronPlatformName === 'linux') {
      const sidecar = join(__dirname, LINUX_SIDECAR)
      if (!existsSync(sidecar)) {
        // The candidate list is picked by the flag, so the x64 pass never
        // points at an aarch64 build (and the arm64 pass never at an x64 one).
        const hint = linuxArm64
          ? 'cross-build with "cargo zigbuild --release --target aarch64-unknown-linux-gnu", ' +
            'or build natively on an arm64 Linux host'
          : 'run "npm run native:build -w @dtoffice/sheets" on an x64 Linux host, ' +
            'or cross-build with "cargo zigbuild --release --target x86_64-unknown-linux-gnu"'
        throw new Error(
          `linux extraResources source missing: ${linuxSidecarCandidates.join(' or ')} (${hint})`,
        )
      }
      assertLinuxSidecarArch(sidecar, linuxArm64)
    }
  },
  dmg: {
    sign: true,
  },
  // Dual-arch universal branch leaves target binary fat for both x64 and arm64.
  // Arm64-only builds thin the packaged copy inside appOutDir so dead x86_64
  // slices (~10.5 MiB) never ship in mac-arm64 installers, then ad-hoc sign and verify.
  afterPack: async (context) => {
    thinMacSidecarIfArm64Only(context)
    linkDuplicateModuleAssets(context)
  },
  afterAllArtifactBuild: 'build/notarize-dmg.js',
}

/** Resources directory of the app electron-builder has just laid out. */
function packedResourcesDir(context) {
  if (context.electronPlatformName === 'darwin') {
    const appName = context?.packager?.appInfo?.productFilename ?? config.productName
    return join(context.appOutDir, `${appName}.app`, 'Contents', 'Resources')
  }
  return join(context.appOutDir, 'resources')
}

// Files smaller than this are left alone: the saving would not pay for the link.
const LINK_DUPLICATES_MIN_BYTES = 64 * 1024

/**
 * Every editor module is its own renderer build, so assets they share (the Carlito
 * fonts, the pdf.js worker and pdf chunk) land byte-identical in several
 * Resources/modules/<module>/renderer trees, ~9 MB in all. Keep the first copy and
 * replace each later copy with a relative symlink to it. The renderer protocol
 * serves files through net.fetch(file://), which follows the link; the mac app
 * signature, the dmg and the zip all keep symlinks. Windows (NSIS) keeps the plain
 * copies. Runs in afterPack, before signing.
 */
function linkDuplicateModuleAssets(context) {
  if (context.electronPlatformName === 'win32') return
  const modulesDir = join(packedResourcesDir(context), 'modules')
  try {
    if (!lstatSync(modulesDir).isDirectory()) return
  } catch {
    return
  }
  const bySize = new Map()
  const walk = (dir) => {
    const entries = readdirSync(dir, { withFileTypes: true }).sort((a, b) =>
      a.name < b.name ? -1 : a.name > b.name ? 1 : 0,
    )
    for (const entry of entries) {
      const path = join(dir, entry.name)
      if (entry.isDirectory()) walk(path)
      else if (entry.isFile()) {
        const { size } = lstatSync(path)
        if (size < LINK_DUPLICATES_MIN_BYTES) continue
        if (!bySize.has(size)) bySize.set(size, [])
        bySize.get(size).push(path)
      }
    }
  }
  walk(modulesDir)
  let saved = 0
  for (const [size, paths] of bySize) {
    if (paths.length < 2) continue
    const firstByHash = new Map()
    for (const path of paths) {
      const hash = createHash('sha256').update(readFileSync(path)).digest('hex')
      const keep = firstByHash.get(hash)
      if (!keep) {
        firstByHash.set(hash, path)
        continue
      }
      rmSync(path)
      symlinkSync(relative(dirname(path), keep), path)
      saved += size
    }
  }
  if (saved > 0)
    console.log(`  • linked duplicate module assets  saved=${(saved / 1e6).toFixed(1)} MB`)
}

function thinMacSidecarIfArm64Only(context) {
  if (context.electronPlatformName !== 'darwin' || includeMacX64) return
  const appName = context?.packager?.appInfo?.productFilename ?? config.productName
  const packedSidecar = join(
    context.appOutDir,
    `${appName}.app`,
    'Contents',
    'Resources',
    'native',
    'xlsx-sidecar',
  )
  if (!existsSync(packedSidecar)) return
  const archs = execFileSync('lipo', ['-archs', packedSidecar], { encoding: 'utf8' })
    .trim()
    .split(/\s+/)
    .filter(Boolean)
  if (archs.length <= 1) {
    if (archs.length === 1 && archs[0] !== 'arm64') {
      throw new Error(
        `mac-arm64 package shipped unexpected xlsx-sidecar arch: [${archs.join(', ')}]`,
      )
    }
    return
  }
  if (!archs.includes('arm64')) {
    throw new Error(`xlsx-sidecar is [${archs.join(', ')}] and cannot be thinned to arm64`)
  }
  const thinnedTmp = `${packedSidecar}.arm64`
  try {
    execFileSync('lipo', ['-thin', 'arm64', packedSidecar, '-output', thinnedTmp], {
      stdio: 'inherit',
    })
    renameSync(thinnedTmp, packedSidecar)
  } catch (err) {
    rmSync(thinnedTmp, { force: true })
    throw err
  }
  // Thinning changes Mach-O headers/slices and invalidates prior ad-hoc signatures;
  // re-sign ad-hoc + verify immediately (Developer ID signing still overrides later).
  execFileSync('codesign', ['--force', '--sign', '-', packedSidecar], { stdio: 'inherit' })
  execFileSync('codesign', ['--verify', '--strict', packedSidecar], { stdio: 'inherit' })
}

// Windows code signing: if DTOFFICE_WIN_SIGN_MODE is explicitly requested, fail
// cleanly instead of invoking an absent scripts/win-sign.cjs helper. Standard
// electron-builder CSC_LINK / CSC_KEY_PASSWORD / Azure Trusted Signing remain
// supported natively; unsigned builds leave win signing unset and rely on
// detached Ed25519 .exe.sig verification (without setting publisherName).
const winSignMode = process.env.DTOFFICE_WIN_SIGN_MODE ?? process.env.GENOFFICE_WIN_SIGN_MODE
if (winSignMode) {
  throw new Error(
    `DTOFFICE_WIN_SIGN_MODE="${winSignMode}" is not configured (scripts/win-sign.cjs is absent). Use CSC_LINK / CSC_KEY_PASSWORD or unset DTOFFICE_WIN_SIGN_MODE — see docs/updater-signing.md.`,
  )
}

let pkgPublish
try {
  pkgPublish =
    JSON.parse(readFileSync(join(__dirname, 'package.json'), 'utf8')).build?.publish ?? null
} catch {
  pkgPublish = null
}
if (updateUrl) {
  config.publish = [
    {
      provider: 'generic',
      url: updateUrl.replace(/\/+$/, ''),
      channel: 'latest',
    },
  ]
} else if (pkgPublish) {
  config.publish = pkgPublish
}

// CI's "-c.extraMetadata.version=..." CLI override deep-merges with this block,
// so the version and all injected feature settings survive together.
const extraMetadata = {}
if (ga4MeasurementId && ga4ApiSecret) {
  extraMetadata.genofficeAnalytics = {
    measurementId: ga4MeasurementId,
    apiSecret: ga4ApiSecret,
  }
}
if (fontCdnUrl) extraMetadata.genofficeFontCdn = { baseUrl: fontCdnUrl }
if (Object.keys(extraMetadata).length) config.extraMetadata = extraMetadata

const requestedCompression = (
  process.env.DTOFFICE_BUILD_COMPRESSION ?? process.env.GENOFFICE_BUILD_COMPRESSION
)?.trim()
if (requestedCompression) {
  if (!VALID_BUILD_COMPRESSIONS.includes(requestedCompression)) {
    throw new Error(
      `Invalid DTOFFICE_BUILD_COMPRESSION="${requestedCompression}" (expected one of: ${VALID_BUILD_COMPRESSIONS.join(', ')})`,
    )
  }
  config.compression = requestedCompression
}

const requestedDmgFormat = (
  process.env.DTOFFICE_DMG_FORMAT ?? process.env.GENOFFICE_DMG_FORMAT
)?.trim()
if (requestedDmgFormat) {
  if (!VALID_DMG_FORMATS.includes(requestedDmgFormat)) {
    throw new Error(
      `Invalid DTOFFICE_DMG_FORMAT="${requestedDmgFormat}" (app-builder-lib schema supports: ${VALID_DMG_FORMATS.join(', ')}; ULMO is not supported by electron-builder)`,
    )
  }
  config.dmg.format = requestedDmgFormat
}

module.exports = config
