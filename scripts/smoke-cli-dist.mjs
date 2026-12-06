#!/usr/bin/env node
/**
 * End-to-end smoke test for the bundled `@dtoffice/cli` distribution
 * (`packages/cli/dist/dtoffice.cjs` + filtered `packages/cli/dist/node_modules`).
 *
 * Copies `packages/cli/dist` into an isolated temp directory outside the repo tree
 * so Node module resolution CANNOT fall back to workspace `node_modules`.
 */
import { execFileSync, spawn } from 'node:child_process'
import {
  cpSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'

const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const cliDistDir = join(repoRoot, 'packages', 'cli', 'dist')
const bundleSrc = join(cliDistDir, 'dtoffice.cjs')
const nodeModulesSrc = join(cliDistDir, 'node_modules')
const pdfiumWasmSrc = join(repoRoot, 'node_modules', '@embedpdf', 'pdfium', 'dist', 'pdfium.wasm')
const sidecarName = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
const sidecarSrc = join(
  repoRoot,
  'apps',
  'sheets',
  'native',
  'xlsx-engine',
  'target',
  'release',
  sidecarName,
)

if (!existsSync(bundleSrc) || !existsSync(nodeModulesSrc)) {
  throw new Error(
    `Missing CLI dist artifacts at ${cliDistDir} (run "npm run build -w @dtoffice/cli" first)`,
  )
}
if (!existsSync(pdfiumWasmSrc)) {
  throw new Error(`Missing pdfium.wasm at ${pdfiumWasmSrc}`)
}
if (!existsSync(sidecarSrc)) {
  throw new Error(`Missing ${sidecarName} at ${sidecarSrc}`)
}

function buildMinimalPdf(text) {
  const content = `BT /F1 24 Tf 72 700 Td (${text}) Tj ET`
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [4 0 R] /Count 1 >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 3 0 R >> >> >>',
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
  ]
  const chunks = ['%PDF-1.4\n']
  const offsets = [0]
  let offset = Buffer.byteLength(chunks[0], 'utf8')
  objects.forEach((body, idx) => {
    const obj = `${idx + 1} 0 obj\n${body}\nendobj\n`
    offsets.push(offset)
    chunks.push(obj)
    offset += Buffer.byteLength(obj, 'utf8')
  })
  const xrefPos = offset
  chunks.push(`xref\n0 ${offsets.length}\n0000000000 65535 f \n`)
  for (let i = 1; i < offsets.length; i++) {
    chunks.push(`${String(offsets[i]).padStart(10, '0')} 00000 n \n`)
  }
  chunks.push(`trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`)
  return Buffer.from(chunks.join(''), 'utf8')
}

async function buildMinimalHwpx() {
  const ns =
    'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core"'
  const zip = new JSZip()
  zip.file('mimetype', 'application/hwp+zip')
  zip.file(
    'version.xml',
    '<?xml version="1.0" encoding="UTF-8"?><hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" application="Hancom Office" version="5.1.0"/>',
  )
  zip.file(
    'META-INF/manifest.xml',
    '<?xml version="1.0" encoding="UTF-8"?><odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
  )
  zip.file(
    'Contents/header.xml',
    `<?xml version="1.0" encoding="UTF-8"?><hh:head ${ns}><hh:refList><hh:fontfaces itemCnt="1"><hh:fontface lang="HANGUL" fontCnt="1"><hh:font id="0" face="함초롬바탕" type="TTF"/></hh:fontface></hh:fontfaces><hh:borderFills itemCnt="1"><hh:borderFill id="1"><hh:leftBorder type="NONE"/><hh:rightBorder type="NONE"/><hh:topBorder type="NONE"/><hh:bottomBorder type="NONE"/></hh:borderFill></hh:borderFills><hh:charProperties itemCnt="1"><hh:charPr id="0" height="1000" textColor="#000000" shadeColor="none"><hh:fontRef hangul="0" latin="0"/></hh:charPr></hh:charProperties><hh:paraProperties itemCnt="1"><hh:paraPr id="0"><hh:align horizontal="JUSTIFY"/></hh:paraPr></hh:paraProperties></hh:refList></hh:head>`,
  )
  zip.file(
    'Contents/section0.xml',
    `<?xml version="1.0" encoding="UTF-8"?><hs:sec ${ns}><hp:p paraPrIDRef="0"><hp:secPr><hp:pagePr landscape="WIDELY" width="59528" height="84188"><hp:margin header="4252" footer="4252" gutter="0" left="8504" right="8504" top="5668" bottom="4252"/></hp:pagePr></hp:secPr><hp:run charPrIDRef="0"><hp:t>Hello HWPX runtime</hp:t></hp:run></hp:p></hs:sec>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function runMcpToolsList(cliBundle) {
  return new Promise((resolvePromise, reject) => {
    const child = spawn(process.execPath, [cliBundle, 'mcp'], {
      stdio: ['pipe', 'pipe', 'pipe'],
      env: { ...process.env, NODE_ENV: 'production' },
    })
    let stdout = ''
    let stderr = ''
    let settled = false
    const timer = setTimeout(() => {
      if (settled) return
      settled = true
      child.kill('SIGKILL')
      reject(new Error(`MCP stdio timed out. stdout=${stdout} stderr=${stderr}`))
    }, 10000)

    child.stderr.on('data', (d) => {
      stderr += String(d)
    })
    child.stdout.on('data', (d) => {
      stdout += String(d)
      for (const line of stdout.split('\n')) {
        if (!line.trim()) continue
        try {
          const msg = JSON.parse(line)
          if (msg.id === 2 && msg.result && Array.isArray(msg.result.tools)) {
            if (settled) return
            settled = true
            clearTimeout(timer)
            child.stdin.end()
            child.kill('SIGTERM')
            resolvePromise(msg.result.tools)
          }
        } catch {
          // Wait for complete JSON line
        }
      }
    })
    child.on('error', (err) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      reject(err)
    })

    const initReq = JSON.stringify({
      jsonrpc: '2.0',
      id: 1,
      method: 'initialize',
      params: {
        protocolVersion: '2024-11-05',
        capabilities: {},
        clientInfo: { name: 'smoke-cli-dist', version: '1.0.0' },
      },
    })
    const initNote = JSON.stringify({
      jsonrpc: '2.0',
      method: 'notifications/initialized',
      params: {},
    })
    const toolsReq = JSON.stringify({
      jsonrpc: '2.0',
      id: 2,
      method: 'tools/list',
      params: {},
    })
    child.stdin.write(`${initReq}\n${initNote}\n${toolsReq}\n`)
  })
}

function runCliCmd(cliBundle, args, cwd) {
  try {
    return execFileSync(process.execPath, [cliBundle, ...args], {
      cwd,
      encoding: 'utf8',
    })
  } catch (err) {
    const stdout = err?.stdout ? String(err.stdout) : ''
    const stderr = err?.stderr ? String(err.stderr) : ''
    throw new Error(
      `Command "dtoffice ${args.join(' ')}" exited ${err?.status ?? '?'}: stdout=${stdout} stderr=${stderr}`,
      { cause: err },
    )
  }
}

async function main() {
  const scratch = mkdtempSync(join(tmpdir(), 'genoffice-cli-dist-smoke-'))
  try {
    // Recreate exact packaged Resources/{cli,wasm} layout in an isolated temp folder
    // so Node resolution CANNOT fall back to workspace node_modules.
    const resourcesDir = join(scratch, 'Resources')
    const isolatedDist = join(resourcesDir, 'cli')
    const isolatedWasm = join(resourcesDir, 'wasm')
    const isolatedNative = join(resourcesDir, 'native')
    const workDir = join(scratch, 'work')
    mkdirSync(isolatedDist, { recursive: true })
    mkdirSync(isolatedWasm, { recursive: true })
    mkdirSync(isolatedNative, { recursive: true })
    mkdirSync(workDir, { recursive: true })

    cpSync(bundleSrc, join(isolatedDist, 'dtoffice.cjs'))
    cpSync(nodeModulesSrc, join(isolatedDist, 'node_modules'), { recursive: true })
    cpSync(pdfiumWasmSrc, join(isolatedWasm, 'pdfium.wasm'))
    cpSync(sidecarSrc, join(isolatedNative, sidecarName))
    const isolatedCli = join(isolatedDist, 'dtoffice.cjs')
    const isolatedRequire = createRequire(isolatedCli)

    // 1. --version
    const versionOut = runCliCmd(isolatedCli, ['--version'], workDir).trim()
    if (!/\d+\.\d+\.\d+/.test(versionOut)) {
      throw new Error(`Unexpected --version output: "${versionOut}"`)
    }

    // Verify jsdom and @rhwp/core (+ rhwp_bg.wasm) load solely from isolated dist/node_modules
    const jsdomPkg = isolatedRequire('jsdom')
    if (typeof jsdomPkg?.JSDOM !== 'function') {
      throw new Error('Failed to load JSDOM from isolated dist/node_modules')
    }
    const rhwpMod = await import(isolatedRequire.resolve('@rhwp/core'))
    const rhwpWasmPath = isolatedRequire.resolve('@rhwp/core/rhwp_bg.wasm')
    rhwpMod.initSync({ module: readFileSync(rhwpWasmPath) })

    // 2. .docx create & convert
    const mdPath = join(workDir, 'input.md')
    const docxPath = join(workDir, 'out.docx')
    const docxMdPath = join(workDir, 'back.md')
    writeFileSync(mdPath, '# Smoke Test\n\nHello DOCX runtime.\n')
    runCliCmd(
      isolatedCli,
      ['create', '--type', 'docx', '--from', mdPath, '--out', docxPath, '--force', '--json'],
      workDir,
    )
    runCliCmd(
      isolatedCli,
      ['convert', docxPath, '--to', 'md', '--out', docxMdPath, '--force', '--json'],
      workDir,
    )
    if (!readFileSync(docxMdPath, 'utf8').includes('Hello DOCX runtime')) {
      throw new Error('DOCX roundtrip markdown missing expected text')
    }

    // 3. .xlsx convert csv -> xlsx -> csv
    const csvInPath = join(workDir, 'input.csv')
    const xlsxPath = join(workDir, 'out.xlsx')
    const csvOutPath = join(workDir, 'back.csv')
    writeFileSync(csvInPath, 'Name,Score\nAlice,42\n')
    runCliCmd(
      isolatedCli,
      ['convert', csvInPath, '--to', 'xlsx', '--out', xlsxPath, '--force', '--json'],
      workDir,
    )
    runCliCmd(
      isolatedCli,
      ['convert', xlsxPath, '--to', 'csv', '--out', csvOutPath, '--force', '--json'],
      workDir,
    )
    if (!readFileSync(csvOutPath, 'utf8').includes('Alice,42')) {
      throw new Error('XLSX roundtrip CSV missing expected row')
    }

    // 4. .pdf read & convert -> docx
    const pdfPath = join(workDir, 'sample.pdf')
    const pdfDocxPath = join(workDir, 'from-pdf.docx')
    writeFileSync(pdfPath, buildMinimalPdf('Hello PDF runtime'))
    const pdfReadJson = JSON.parse(
      runCliCmd(isolatedCli, ['pdf', 'read', pdfPath, '--json'], workDir),
    )
    const pdfTextStr = JSON.stringify(pdfReadJson)
    if (!pdfTextStr.includes('Hello PDF runtime')) {
      throw new Error(`PDF read missing expected text: ${pdfTextStr}`)
    }
    runCliCmd(
      isolatedCli,
      ['convert', pdfPath, '--to', 'docx', '--out', pdfDocxPath, '--force', '--json'],
      workDir,
    )
    if (statSync(pdfDocxPath).size === 0) {
      throw new Error('Converted PDF -> DOCX is empty')
    }

    // 5. .hwpx convert -> docx
    const hwpxPath = join(workDir, 'sample.hwpx')
    const hwpxDocxPath = join(workDir, 'from-hwpx.docx')
    writeFileSync(hwpxPath, await buildMinimalHwpx())
    runCliCmd(
      isolatedCli,
      ['convert', hwpxPath, '--to', 'docx', '--out', hwpxDocxPath, '--force', '--json'],
      workDir,
    )
    if (statSync(hwpxDocxPath).size === 0) {
      throw new Error('Converted HWPX -> DOCX is empty')
    }

    // 6. MCP stdio tools/list
    const tools = await runMcpToolsList(isolatedCli)
    const toolNames = tools.map((t) => t.name)
    if (!toolNames.includes('convert') || !toolNames.includes('create_docx')) {
      throw new Error(`Unexpected MCP tools/list: ${toolNames.slice(0, 10).join(', ')}`)
    }

    console.log(
      JSON.stringify(
        {
          ok: true,
          version: versionOut,
          docxBytes: statSync(docxPath).size,
          xlsxBytes: statSync(xlsxPath).size,
          pdfDocxBytes: statSync(pdfDocxPath).size,
          hwpxDocxBytes: statSync(hwpxDocxPath).size,
          mcpToolsCount: tools.length,
        },
        null,
        2,
      ),
    )
  } finally {
    rmSync(scratch, { recursive: true, force: true })
  }
}

main().catch((err) => {
  console.error(
    `[smoke-cli-dist] FAILED: ${err instanceof Error ? err.stack || err.message : String(err)}`,
  )
  process.exit(1)
})
