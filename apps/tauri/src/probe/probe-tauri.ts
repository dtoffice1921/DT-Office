/**
 * Layout probe trigger in the Tauri build: when the app runs with
 * DTO_LAYOUT_PROBE_OUT (CI, tools/tauri/probe-layout.mjs), the document window
 * measures itself and hands the result to Rust, which writes it and exits.
 * Otherwise `dto-probe:config` answers null and nothing happens.
 */
import { ipcRenderer } from '../compat/electron-shim'
import { runLayoutProbe, type ProbeCase } from './layout-probe'

const log = (line: string) => ipcRenderer.invoke('dto-probe:log', line).catch(() => {})

async function main(): Promise<void> {
  const config = (await ipcRenderer.invoke('dto-probe:config')) as { cases: ProbeCase[] } | null
  if (!config) return
  // page errors would otherwise vanish in a headless run
  window.addEventListener('error', (e) => void log(`error: ${e.message}`))
  window.addEventListener('unhandledrejection', (e) => void log(`rejection: ${String(e.reason)}`))
  void log(`measuring ${config.cases?.length ?? 0} cases`)
  const result = await runLayoutProbe(config.cases ?? [], 'webkit')
  void log(`measured: ${result.pages} pages${result.error ? `, ${result.error}` : ''}`)
  await ipcRenderer.invoke('dto-probe:result', result)
}

main().catch((error: unknown) => void log(`failed: ${String(error)}`))
