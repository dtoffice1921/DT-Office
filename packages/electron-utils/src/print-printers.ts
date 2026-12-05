/**
 * Cross-platform printer list and OS default printer resolution.
 *
 * Electron 23+ removed `isDefault` from `webContents.getPrintersAsync()`.
 * This module combines Chromium's installed printer list with each OS's own
 * printer query (`lpstat` on macOS/Linux, Registry + Win32_Printer CIM on
 * Windows) so every Print dialog detects the live OS default printer and
 * whether it is currently available.
 */
import { execFile } from 'node:child_process'
import { readFile } from 'node:fs/promises'
import { homedir } from 'node:os'
import { join } from 'node:path'
import type { PrinterInfo, PrinterInventory } from './print-selection'

export interface RawElectronPrinter {
  name: string
  displayName?: string
  description?: string
  options?: object
  isDefault?: boolean
}

export interface ListSystemPrintersDeps {
  platform?: NodeJS.Platform
  execFileFn?: typeof execFile
}

interface ExecResult {
  ok: boolean
  stdout: string
}

const UNAVAILABLE_CUPS_REASONS = new Set([
  'paused',
  'offline-report',
  'shutdown',
  'stopped',
])

function execText(
  execFileFn: typeof execFile,
  cmd: string,
  args: string[],
  options: { timeout: number; windowsHide?: boolean; env?: NodeJS.ProcessEnv },
): Promise<ExecResult> {
  return new Promise((resolve) => {
    execFileFn(cmd, args, options, (err, stdout) => {
      if (err) {
        resolve({ ok: false, stdout: typeof stdout === 'string' ? stdout : String(stdout ?? '') })
        return
      }
      resolve({ ok: true, stdout: typeof stdout === 'string' ? stdout : String(stdout ?? '') })
    })
  })
}

/** Parses `lpstat -d` output (`system default destination: <name>` or localized `<label>: <name>`). */
export function parseLpstatDefault(
  stdout: string,
  knownQueues?: ReadonlySet<string>,
): string | null {
  const enMatch = /^system default destination:\s*(.+?)\s*$/m.exec(stdout)
  if (enMatch?.[1]) return enMatch[1].trim() || null
  if (knownQueues && knownQueues.size > 0) {
    for (const line of stdout.split(/\r?\n/)) {
      const m = /^[^:\n]+:\s*(\S+)\s*$/.exec(line.trim())
      if (m?.[1] && knownQueues.has(m[1])) return m[1]
    }
  }
  return null
}

/**
 * Parses `/usr/bin/lpoptions` (with no `-p` flag) stdout, extracting the
 * default queue name from `printer-uri-supported=ipp://.../printers/<name>`.
 * This is 100% locale-independent on macOS where `lpstat -d` is localized.
 */
export function parseLpoptionsDefaultUri(stdout: string): string | null {
  const match = /printer-uri-supported=\S*\/printers\/([^\s/]+)/.exec(stdout)
  if (!match?.[1]) return null
  try {
    return decodeURIComponent(match[1]).trim() || null
  } catch {
    return match[1].trim() || null
  }
}

/** Parses `~/.cups/lpoptions` for `Default <queue>`. */
export function parseCupsUserLpoptionsDefault(content: string): string | null {
  const match = /^\s*Default\s+(\S+)/m.exec(content)
  return match?.[1]?.trim() || null
}

/** Parses `LC_ALL=C lpstat -p` output for queues currently disabled/stopped. */
export function parseLpstatDisabledPrinters(stdout: string): Set<string> {
  const disabled = new Set<string>()
  for (const line of stdout.split(/\r?\n/)) {
    const match = /^printer\s+(\S+)\s+disabled\b/i.exec(line.trim())
    if (match?.[1]) disabled.add(match[1])
  }
  return disabled
}

/**
 * Checks CUPS printer availability using Chromium's IPP attributes and
 * `lpstat -p` disabled state.
 */
export function isCupsPrinterAvailable(
  options: object | undefined,
  disabledQueues: ReadonlySet<string>,
  queueName: string,
): boolean {
  if (disabledQueues.has(queueName)) return false
  if (!options) return true
  const rec = options as Record<string, unknown>
  // IPP printer-state 5 = stopped
  if (rec['printer-state'] === '5') return false
  const reasons = rec['printer-state-reasons']
  if (typeof reasons === 'string') {
    for (const raw of reasons.split(',')) {
      const token = raw.trim().toLowerCase()
      if (UNAVAILABLE_CUPS_REASONS.has(token)) return false
    }
  }
  return true
}

/**
 * Parses `reg query "HKCU\Software\Microsoft\Windows NT\CurrentVersion\Windows" /v Device`
 * where the value has the form `<PrinterName>,<Driver>,<Port>`.
 */
export function parseWindowsDefaultPrinterReg(stdout: string): string | null {
  for (const line of stdout.split(/\r?\n/)) {
    const match = /^\s*Device\s+REG_\w+\s+(.+?)\s*$/i.exec(line)
    if (!match?.[1]) continue
    const raw = match[1].trim()
    if (!raw) return null
    // Standard Windows profile string: "<printer>,<driver>,<port>"
    const triple = /^(.+?),[^,]*,[^,]*$/.exec(raw)
    if (triple?.[1]) return triple[1].trim() || null
    const comma = raw.indexOf(',')
    return (comma >= 0 ? raw.slice(0, comma) : raw).trim() || null
  }
  return null
}

export interface WindowsCimPrinter {
  name: string
  isDefault: boolean
  available: boolean
}

/** Parses JSON produced by `Get-CimInstance Win32_Printer | Select-Object Name,Default,WorkOffline,PrinterStatus | ConvertTo-Json -Compress`. */
export function parseWindowsCimPrinters(stdout: string): WindowsCimPrinter[] {
  const trimmed = stdout.trim()
  if (!trimmed) return []
  let parsed: unknown
  try {
    parsed = JSON.parse(trimmed)
  } catch {
    return []
  }
  const items = Array.isArray(parsed) ? parsed : [parsed]
  const out: WindowsCimPrinter[] = []
  for (const item of items) {
    if (typeof item !== 'object' || item === null) continue
    const rec = item as Record<string, unknown>
    if (typeof rec.Name !== 'string' || !rec.Name.trim()) continue
    const workOffline = rec.WorkOffline === true
    // Win32_Printer.PrinterStatus: 7 = Offline
    const status = typeof rec.PrinterStatus === 'number' ? rec.PrinterStatus : undefined
    const available = !workOffline && status !== 7
    out.push({
      name: rec.Name.trim(),
      isDefault: rec.Default === true,
      available,
    })
  }
  return out
}

function findMatchingPrinterName(
  printers: readonly RawElectronPrinter[],
  target: string,
  caseInsensitive: boolean,
): string | null {
  const exact = printers.find((p) => p.name === target)
  if (exact) return exact.name
  if (caseInsensitive) {
    const needle = target.trim().toLowerCase()
    const match = printers.find(
      (p) => p.name.trim().toLowerCase() === needle || p.displayName?.trim().toLowerCase() === needle,
    )
    if (match) return match.name
  }
  return null
}

async function queryUnixPrinterState(
  platform: 'darwin' | 'linux',
  execFileFn: typeof execFile,
  knownQueues: ReadonlySet<string>,
): Promise<{
  defaultName: string | null
  disabledQueues: Set<string>
}> {
  const lpstat = platform === 'darwin' ? '/usr/bin/lpstat' : 'lpstat'
  const lpoptions = platform === 'darwin' ? '/usr/bin/lpoptions' : 'lpoptions'
  const env = { ...process.env, LC_ALL: 'C', LANG: 'C' }
  const [lpoptRes, defRes, statusRes, userLpopt] = await Promise.all([
    execText(execFileFn, lpoptions, [], { timeout: 3_000, env }),
    execText(execFileFn, lpstat, ['-d'], { timeout: 3_000, env }),
    execText(execFileFn, lpstat, ['-p'], { timeout: 3_000, env }),
    readFile(join(homedir(), '.cups', 'lpoptions'), 'utf8').catch(() => ''),
  ])
  const fromLpoptions = lpoptRes.ok ? parseLpoptionsDefaultUri(lpoptRes.stdout) : null
  const fromUserFile = userLpopt ? parseCupsUserLpoptionsDefault(userLpopt) : null
  const fromLpstat = defRes.ok ? parseLpstatDefault(defRes.stdout, knownQueues) : null
  return {
    defaultName: fromLpoptions ?? fromLpstat ?? fromUserFile,
    disabledQueues: statusRes.ok ? parseLpstatDisabledPrinters(statusRes.stdout) : new Set(),
  }
}

async function queryWindowsPrinterState(execFileFn: typeof execFile): Promise<{
  defaultName: string | null
  availabilityByName: Map<string, boolean>
}> {
  const [regRes, cimRes] = await Promise.all([
    execText(
      execFileFn,
      'reg',
      ['query', 'HKCU\\Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows', '/v', 'Device'],
      { timeout: 2_500, windowsHide: true },
    ),
    execText(
      execFileFn,
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-WindowStyle',
        'Hidden',
        '-Command',
        'Get-CimInstance -ClassName Win32_Printer | Select-Object Name,Default,WorkOffline,PrinterStatus | ConvertTo-Json -Compress',
      ],
      { timeout: 3_500, windowsHide: true },
    ),
  ])
  const regDefault = regRes.ok ? parseWindowsDefaultPrinterReg(regRes.stdout) : null
  const cimPrinters = cimRes.ok ? parseWindowsCimPrinters(cimRes.stdout) : []
  const cimDefault = cimPrinters.find((p) => p.isDefault)?.name ?? null
  const availabilityByName = new Map<string, boolean>()
  for (const entry of cimPrinters) {
    availabilityByName.set(entry.name.toLowerCase(), entry.available)
  }
  return {
    defaultName: regDefault ?? cimDefault,
    availabilityByName,
  }
}

/**
 * Lists installed printers from Chromium and resolves the current OS default
 * printer + availability without mutating system settings.
 */
export async function listSystemPrinters(
  getElectronPrinters: () => Promise<readonly RawElectronPrinter[]>,
  deps: ListSystemPrintersDeps = {},
): Promise<PrinterInventory> {
  const platform = deps.platform ?? process.platform
  const execFileFn = deps.execFileFn ?? execFile

  if (platform === 'win32') {
    const [rawPrinters, winState] = await Promise.all([
      getElectronPrinters(),
      queryWindowsPrinterState(execFileFn),
    ])
    const fallbackDefault = rawPrinters.find((p) => p.isDefault)?.name ?? null
    const rawDefaultName = winState.defaultName ?? fallbackDefault
    const matchedDefaultName = rawDefaultName
      ? findMatchingPrinterName(rawPrinters, rawDefaultName, true)
      : null

    const printers: PrinterInfo[] = rawPrinters.map((p) => {
      const cimAvailable = winState.availabilityByName.get(p.name.trim().toLowerCase())
      const available = cimAvailable ?? true
      const isDefault = matchedDefaultName !== null && p.name === matchedDefaultName
      return {
        name: p.name,
        displayName: p.displayName || p.name,
        ...(isDefault ? { isDefault: true } : {}),
        available,
      }
    })

    const matched = matchedDefaultName
      ? printers.find((p) => p.name === matchedDefaultName)
      : undefined
    return {
      printers,
      defaultPrinterName: matchedDefaultName ?? rawDefaultName,
      defaultPrinterAvailable: matched !== undefined && matched.available !== false,
    }
  }

  if (platform === 'darwin' || platform === 'linux') {
    const rawPrinters = await getElectronPrinters()
    const knownQueues = new Set(rawPrinters.map((p) => p.name))
    const unixState = await queryUnixPrinterState(platform, execFileFn, knownQueues)
    const fallbackDefault = rawPrinters.find((p) => p.isDefault)?.name ?? null
    const rawDefaultName = unixState.defaultName ?? fallbackDefault
    const matchedDefaultName = rawDefaultName
      ? findMatchingPrinterName(rawPrinters, rawDefaultName, false)
      : null

    const printers: PrinterInfo[] = rawPrinters.map((p) => {
      const available = isCupsPrinterAvailable(p.options, unixState.disabledQueues, p.name)
      const isDefault = matchedDefaultName !== null && p.name === matchedDefaultName
      return {
        name: p.name,
        displayName: p.displayName || p.name,
        ...(isDefault ? { isDefault: true } : {}),
        available,
      }
    })

    const matched = matchedDefaultName
      ? printers.find((p) => p.name === matchedDefaultName)
      : undefined
    return {
      printers,
      defaultPrinterName: matchedDefaultName ?? rawDefaultName,
      defaultPrinterAvailable: matched !== undefined && matched.available !== false,
    }
  }

  const rawPrinters = await getElectronPrinters()
  const fallbackDefault = rawPrinters.find((p) => p.isDefault)?.name ?? null
  const printers: PrinterInfo[] = rawPrinters.map((p) => ({
    name: p.name,
    displayName: p.displayName || p.name,
    ...(fallbackDefault !== null && p.name === fallbackDefault ? { isDefault: true } : {}),
    available: true,
  }))
  return {
    printers,
    defaultPrinterName: fallbackDefault,
    defaultPrinterAvailable: fallbackDefault !== null,
  }
}
