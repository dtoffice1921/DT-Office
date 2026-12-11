// Measure every layout target in the Tauri build (WebKit).
//
//   node probe-tauri.mjs --exe <dt-office binary> --out tauri.json [--only ids] [--timeout 150]
//
// One app launch per document: the app opens it, the layout probe
// (apps/tauri/src/probe) measures it and the app exits (DTO_LAYOUT_PROBE_OUT).
// On Linux without a display it runs under xvfb-run.
import { spawn } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { layoutTargets, option } from './targets.mjs'

const exe = option('exe')
const out = option('out', 'tauri.json')
const timeoutSec = Number(option('timeout', '150'))
if (!exe) {
  console.error('usage: probe-tauri.mjs --exe <binary> --out <file.json> [--only ids]')
  process.exit(2)
}

function run(target, work) {
  const casesFile = join(work, 'cases.json')
  const resultFile = join(work, 'result.json')
  rmSync(resultFile, { force: true })
  writeFileSync(casesFile, JSON.stringify(target.cases ?? []))
  const env = {
    ...process.env,
    DTO_LAYOUT_PROBE_OUT: resultFile,
    DTO_LAYOUT_PROBE_CASES: casesFile,
    DTO_WINDOW_SIZE: process.env.DTO_WINDOW_SIZE ?? '1360x1500',
  }
  const headless = process.platform === 'linux' && !process.env.DISPLAY
  const [cmd, args] = headless
    ? ['xvfb-run', ['-a', '-s', '-screen 0 1600x1600x24', exe, target.docx]]
    : [exe, [target.docx]]
  return new Promise((resolvePromise) => {
    const started = Date.now()
    const child = spawn(cmd, args, { env, stdio: ['ignore', 'pipe', 'pipe'] })
    let log = ''
    child.stdout.on('data', (d) => (log += d))
    child.stderr.on('data', (d) => (log += d))
    const timer = setTimeout(() => child.kill('SIGKILL'), timeoutSec * 1000)
    child.on('close', () => {
      clearTimeout(timer)
      let result
      try {
        result = JSON.parse(readFileSync(resultFile, 'utf8'))
      } catch {
        result = {
          error: `no result after ${Math.round((Date.now() - started) / 1000)}s`,
          log: log
            .split('\n')
            .filter((l) => !/libEGL|DRI3/.test(l))
            .slice(-15)
            .join('\n'),
        }
      }
      result.wallMs = Date.now() - started
      resolvePromise(result)
    })
  })
}

const work = mkdtempSync(join(tmpdir(), 'dto-probe-'))
const results = {}
const targets = layoutTargets({ only: option('only') })
for (const [i, target] of targets.entries()) {
  const result = await run(target, work)
  results[target.id] = result
  console.log(
    `[${i + 1}/${targets.length}] ${target.id}: ${result.error ? `ERROR ${result.error}` : `${result.pages} pages`} (${result.wallMs} ms)`,
  )
  writeFileSync(out, JSON.stringify({ engine: 'tauri-webkit', results }, null, 1))
}
rmSync(work, { recursive: true, force: true })
