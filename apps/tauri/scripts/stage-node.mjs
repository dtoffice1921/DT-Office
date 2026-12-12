// Stage the Node half of DT Office Lite into apps/tauri/src-tauri/node-resources,
// laid out like the Electron build's Contents/Resources so the bundled CLI finds
// its assets the same way (packages/cli/src/resources.ts):
//
//   node/node                    Node.js runtime (official build, SHA-256 checked)
//   cli/genoffice[.cjs]          the genoffice CLI and MCP server (+ node_modules, skills)
//   wasm/*.wasm                  PDFium, HarfBuzz subset, rhwp
//   native/xlsx-sidecar          the Sheets Rust engine (built here with cargo)
//   sidecar/office-sidecar.cjs   Sheets, Slides and PDF main-process code (build-sidecar.mjs)
//   ocr/vision-ocr               macOS Vision OCR helper, when it has been compiled
//   gsk/node_modules/...         Genspark CLI (web search, image generation)
//
// tauri.conf.json bundles each folder into Contents/Resources.
//
// Usage: node scripts/stage-node.mjs [--arch x64|arm64] [--platform darwin|linux]
//        [--node <path to an existing node binary>] [--skip-sidecar]
// Needs `npm run build -w @genoffice/cli` first.
import { execFileSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import {
  chmodSync,
  cpSync,
  existsSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const tauriRoot = resolve(here, '..')
const repo = resolve(tauriRoot, '../..')
const out = join(tauriRoot, 'src-tauri/node-resources')

/** Node line the Lite build ships; the Electron build's own Node is 22 too. */
export const NODE_LINE = 'latest-v22.x'

function option(name, fallback) {
  const i = process.argv.indexOf(`--${name}`)
  return i >= 0 ? process.argv[i + 1] : fallback
}

const arch = option('arch', process.arch === 'arm64' ? 'arm64' : 'x64')
const platform = option('platform', process.platform === 'darwin' ? 'darwin' : 'linux')
const localNode = option('node', '')
const skipSidecar = process.argv.includes('--skip-sidecar')

function copy(from, to, { optional = false } = {}) {
  const src = join(repo, from)
  if (!existsSync(src)) {
    if (optional) {
      console.log(`[stage-node] skip (not built): ${from}`)
      return
    }
    throw new Error(`stage-node: missing ${from}`)
  }
  mkdirSync(dirname(join(out, to)), { recursive: true })
  cpSync(src, join(out, to), { recursive: true, dereference: true })
}

async function fetchOk(url) {
  const res = await fetch(url)
  if (!res.ok) throw new Error(`stage-node: ${url} answered ${res.status}`)
  return res
}

/** Download the official Node build for the target and keep only the binary. */
async function stageNode() {
  const target = join(out, 'node/node')
  mkdirSync(dirname(target), { recursive: true })
  if (localNode) {
    cpSync(localNode, target)
    chmodSync(target, 0o755)
    return
  }
  const base = `https://nodejs.org/dist/${NODE_LINE}/`
  const sums = await (await fetchOk(`${base}SHASUMS256.txt`)).text()
  const line = sums
    .split('\n')
    .find((l) => l.endsWith(`-${platform}-${arch}.tar.gz`) && l.includes(' node-v'))
  if (!line) throw new Error(`stage-node: no Node build for ${platform}-${arch}`)
  const [sha, file] = line.trim().split(/\s+/)
  const bytes = Buffer.from(await (await fetchOk(base + file)).arrayBuffer())
  const got = createHash('sha256').update(bytes).digest('hex')
  if (got !== sha) throw new Error(`stage-node: ${file} checksum ${got} != ${sha}`)
  const work = join(tmpdir(), `dto-node-${process.pid}`)
  mkdirSync(work, { recursive: true })
  const tarball = join(work, file)
  writeFileSync(tarball, bytes)
  const folder = file.replace(/\.tar\.gz$/, '')
  execFileSync('tar', ['-xzf', tarball, '-C', work, `${folder}/bin/node`, `${folder}/LICENSE`])
  cpSync(join(work, folder, 'bin/node'), target)
  cpSync(join(work, folder, 'LICENSE'), join(out, 'node/LICENSE'))
  chmodSync(target, 0o755)
  rmSync(work, { recursive: true, force: true })
  console.log(`[stage-node] ${file} (sha256 ${sha.slice(0, 12)}…)`)
}

function stageSidecar() {
  if (skipSidecar) return
  const crate = join(repo, 'apps/sheets/native/xlsx-engine')
  const triple = { 'darwin-x64': 'x86_64-apple-darwin', 'darwin-arm64': 'aarch64-apple-darwin' }[
    `${platform}-${arch}`
  ]
  const args = ['build', '--release', '--manifest-path', join(crate, 'Cargo.toml')]
  if (triple && process.platform === 'darwin') args.push('--target', triple)
  execFileSync('cargo', args, { stdio: 'inherit' })
  const built =
    triple && process.platform === 'darwin'
      ? join(crate, 'target', triple, 'release/xlsx-sidecar')
      : join(crate, 'target/release/xlsx-sidecar')
  mkdirSync(join(out, 'native'), { recursive: true })
  cpSync(built, join(out, 'native/xlsx-sidecar'))
  chmodSync(join(out, 'native/xlsx-sidecar'), 0o755)
}

async function main() {
  if (!existsSync(join(repo, 'packages/cli/dist/genoffice.cjs'))) {
    throw new Error('stage-node: build the CLI first (npm run build -w @genoffice/cli)')
  }
  rmSync(out, { recursive: true, force: true })
  mkdirSync(out, { recursive: true })
  await stageNode()

  copy('packages/cli/dist/genoffice.cjs', 'cli/genoffice.cjs')
  copy('packages/cli/dist/node_modules', 'cli/node_modules')
  copy('packages/cli/bin/genoffice', 'cli/genoffice')
  chmodSync(join(out, 'cli/genoffice'), 0o755)
  copy('packages/cli/package.json', 'cli/package.json')
  copy('skills/genoffice/SKILL.md', 'cli/skills/genoffice/SKILL.md')
  copy('skills/recommended', 'cli/skills/recommended')

  copy('node_modules/@embedpdf/pdfium/dist/pdfium.wasm', 'wasm/pdfium.wasm')
  copy('apps/pdf/node_modules/harfbuzzjs/hb-subset.wasm', 'wasm/hb-subset.wasm', {
    optional: true,
  })
  copy('node_modules/harfbuzzjs/hb-subset.wasm', 'wasm/hb-subset.wasm', { optional: true })
  copy('node_modules/@rhwp/core/rhwp_bg.wasm', 'wasm/rhwp_bg.wasm')

  copy('node_modules/@genspark/cli', 'gsk/node_modules/@genspark/cli', { optional: true })
  copy('node_modules/@genspark/cli/node_modules/commander', 'gsk/node_modules/commander', {
    optional: true,
  })
  copy('node_modules/ws', 'gsk/node_modules/ws', { optional: true })

  if (platform === 'darwin') {
    copy('packages/pdf2docx/ocr-helper/vision-ocr', 'ocr/vision-ocr', { optional: true })
  }
  stageSidecar()
  execFileSync(process.execPath, [join(here, 'build-sidecar.mjs')], { stdio: 'inherit' })

  const manifest = JSON.parse(readFileSync(join(repo, 'packages/cli/package.json'), 'utf8'))
  console.log(`[stage-node] staged genoffice ${manifest.version} for ${platform}-${arch} in ${out}`)
}

const isMain = process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)
if (isMain) await main()
