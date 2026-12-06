/// Driver option groups and duplex capabilities as reported by CUPS
/// (`lpoptions -p <queue> -l`, `/etc/cups/ppd/<queue>.ppd`, `ipptool`) on
/// macOS/Linux and `.NET PrinterSettings` (`DeviceCapabilities DC_DUPLEX`)
/// on Windows. Option names and values are charset-guarded before reaching
/// spawn arguments.

import { execFile } from 'node:child_process'
import { readFile } from 'node:fs/promises'
import type {
  DuplexConstraints,
  DuplexMechanism,
  PrintDuplex,
  PrinterCapabilities,
  PrinterOption,
} from './print-selection'

export type { PrinterOption }

const OPTION_NAME_RE = /^[A-Za-z0-9_.+-]{1,64}$/
const OPTION_VALUE_RE = /^[A-Za-z0-9_.+-]{1,64}$/
const QUEUE_NAME_RE = /^[A-Za-z0-9_.+-]{1,128}$/

/** the groups the print dialog knows how to present, in presentation order */
export const DRIVER_OPTION_NAMES: readonly string[] = [
  'cupsPrintQuality',
  'ColorModel',
  'MediaType',
]

export function isValidOptionName(value: unknown): value is string {
  return typeof value === 'string' && OPTION_NAME_RE.test(value)
}

export function isValidOptionValue(value: unknown): value is string {
  return typeof value === 'string' && OPTION_VALUE_RE.test(value)
}

export function parseLpOptions(raw: string): PrinterOption[] {
  const out: PrinterOption[] = []
  for (const line of raw.split('\n')) {
    const m = /^([A-Za-z0-9_.+-]+)\/([^:\n]{1,128}):\s*(.+)$/.exec(line.trim())
    if (!m || m[1] === undefined || m[2] === undefined || m[3] === undefined) continue
    const name = m[1]
    const translation = m[2]
    const values: string[] = []
    let defaultValue: string | undefined
    for (const token of m[3].split(/\s+/)) {
      const isDefault = token.startsWith('*')
      const value = isDefault ? token.slice(1) : token
      if (!OPTION_VALUE_RE.test(value)) continue
      if (isDefault) defaultValue = value
      if (!values.includes(value)) values.push(value)
    }
    if (!OPTION_NAME_RE.test(name) || values.length === 0) continue
    out.push({
      name,
      translation: translation.trim(),
      values,
      ...(defaultValue ? { defaultValue } : {}),
    })
  }
  return out
}

/**
 * Extracts paper sizes and media types that forbid 2-sided printing from a
 * PPD file (`*UIConstraints`, `*NonUIConstraints`, and Canon `*%CNUIConflict`).
 */
export function parsePpdDuplexConstraints(ppdText: string): DuplexConstraints {
  const disabledPageSizes = new Set<string>()
  const disabledMediaTypes = new Set<string>()
  const isDuplexEnableTerm = (key: string, val: string): boolean =>
    (key === 'CNDuplex' && val === 'True') ||
    (key === 'Duplex' && (val === 'DuplexNoTumble' || val === 'DuplexTumble'))

  const recordConstraint = (k1: string, v1: string, k2: string, v2: string): void => {
    let targetKey: string | null = null
    let targetVal: string | null = null
    if (isDuplexEnableTerm(k1, v1)) {
      targetKey = k2
      targetVal = v2
    } else if (isDuplexEnableTerm(k2, v2)) {
      targetKey = k1
      targetVal = v1
    }
    if (!targetKey || !targetVal) return
    if (targetKey === 'PageSize' || targetKey === 'PageRegion') disabledPageSizes.add(targetVal)
    else if (targetKey === 'MediaType') disabledMediaTypes.add(targetVal)
  }

  for (const rawLine of ppdText.split(/\r?\n/)) {
    const line = rawLine.trim()
    const uiMatch = /^\*(?:Non)?UIConstraints:\s*\*(\S+)\s+(\S+)\s+\*(\S+)\s+(\S+)/.exec(line)
    if (uiMatch?.[1] && uiMatch[2] && uiMatch[3] && uiMatch[4]) {
      recordConstraint(uiMatch[1], uiMatch[2], uiMatch[3], uiMatch[4])
      continue
    }
    // Canon CAPT PPD conflict syntax: *%CNUIConflict: *PageSize(A5):*CNDuplex(True)
    const cnMatch = /^\*%CNUIConflict:\s*\*([^(:\s]+)\(([^)]+)\):\*([^(:\s]+)\(([^)]+)\)/.exec(line)
    if (cnMatch?.[1] && cnMatch[2] && cnMatch[3] && cnMatch[4]) {
      recordConstraint(cnMatch[1], cnMatch[2], cnMatch[3], cnMatch[4])
    }
  }

  return {
    disabledPageSizes: [...disabledPageSizes],
    disabledMediaTypes: [...disabledMediaTypes],
  }
}

/** Parses `ipptool -tv ... get-printer-attributes.test` output for `sides-supported`. */
export function parseIppSidesSupported(stdout: string): PrintDuplex[] {
  const match = /^\s*sides-supported\s*\([^)]+\)\s*=\s*(.+)$/m.exec(stdout)
  if (!match?.[1]) return []
  const tokens = match[1]
    .split(',')
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean)
  const modes: PrintDuplex[] = []
  if (tokens.includes('one-sided')) modes.push('simplex')
  if (tokens.includes('two-sided-long-edge')) modes.push('longEdge')
  if (tokens.includes('two-sided-short-edge')) modes.push('shortEdge')
  return modes
}

export function parseWindowsPrinterCapabilitiesJson(
  stdout: string,
): { valid: boolean; canDuplex: boolean; paperSizes: string[] } | null {
  const trimmed = stdout.trim()
  if (!trimmed) return null
  try {
    const parsed = JSON.parse(trimmed) as Record<string, unknown>
    if (typeof parsed !== 'object' || parsed === null) return null
    const valid = parsed.valid === true
    const canDuplex = parsed.canDuplex === true
    const paperSizes = Array.isArray(parsed.paperSizes)
      ? parsed.paperSizes.filter((v): v is string => typeof v === 'string' && v.trim().length > 0)
      : []
    return { valid, canDuplex, paperSizes }
  } catch {
    return null
  }
}

/** Derives CUPS duplex capability & mechanism from `lpoptions -l` + optional IPP `sides-supported`. */
export function detectCupsDuplexCapabilities(
  allOptions: readonly PrinterOption[],
  ippSides: readonly PrintDuplex[] = [],
  constraints?: DuplexConstraints,
): PrinterCapabilities {
  const pageSizeOpt = allOptions.find((g) => g.name === 'PageSize')
  const driverOptions = allOptions.filter((g) => DRIVER_OPTION_NAMES.includes(g.name))

  let duplexSupported = false
  let duplexMechanism: DuplexMechanism = 'none'
  const supportedDuplexModes: PrintDuplex[] = ['simplex']

  // 1. Standard CUPS PPD `Duplex` option (DuplexNoTumble / DuplexTumble)
  const stdDuplex = allOptions.find((g) => g.name === 'Duplex')
  if (stdDuplex) {
    const hasLong = stdDuplex.values.some((v) => /DuplexNoTumble/i.test(v))
    const hasShort = stdDuplex.values.some((v) => /DuplexTumble/i.test(v))
    if (hasLong || hasShort) {
      duplexSupported = true
      duplexMechanism = 'cups-sides'
      if (hasLong) supportedDuplexModes.push('longEdge')
      if (hasShort) supportedDuplexModes.push('shortEdge')
    }
  }

  // 2. Canon CAPT PPD `CNDuplex` (*False / True) + `BindEdge` (*Left / Top)
  if (!duplexSupported) {
    const cnDuplex = allOptions.find((g) => g.name === 'CNDuplex')
    if (cnDuplex && cnDuplex.values.some((v) => v === 'True')) {
      duplexSupported = true
      duplexMechanism = 'cups-cnduplex'
      const bindEdge = allOptions.find((g) => g.name === 'BindEdge')
      if (!bindEdge || bindEdge.values.some((v) => v === 'Left')) {
        supportedDuplexModes.push('longEdge')
      }
      if (!bindEdge || bindEdge.values.some((v) => v === 'Top')) {
        supportedDuplexModes.push('shortEdge')
      }
    }
  }

  // 3. IPP Everywhere `sides-supported` fallback (when PPD has neither Duplex nor CNDuplex)
  if (!duplexSupported && ippSides.some((m) => m !== 'simplex')) {
    duplexSupported = true
    duplexMechanism = 'cups-sides'
    for (const m of ippSides) {
      if (m !== 'simplex' && !supportedDuplexModes.includes(m)) supportedDuplexModes.push(m)
    }
  }

  return {
    duplexSupported,
    supportedDuplexModes,
    duplexMechanism,
    ...(constraints ? { duplexConstraints: constraints } : {}),
    ...(pageSizeOpt ? { pageSizes: pageSizeOpt.values } : {}),
    ...(pageSizeOpt?.defaultValue ? { defaultPageSize: pageSizeOpt.defaultValue } : {}),
    options: driverOptions,
  }
}

/** Queries one queue's option groups; any failure (unknown queue, no
 * lpoptions) resolves empty — the dialog then simply shows nothing extra. */
export async function queryPrinterOptions(
  queue: string,
  execFileFn: typeof execFile = execFile,
): Promise<PrinterOption[]> {
  return new Promise((resolve) => {
    execFileFn('/usr/bin/lpoptions', ['-p', queue, '-l'], (err, stdout) => {
      if (err) resolve([])
      else resolve(parseLpOptions(String(stdout)))
    })
  })
}

export interface QueryPrinterCapabilitiesDeps {
  platform?: NodeJS.Platform
  execFileFn?: typeof execFile
  readFileFn?: (path: string) => Promise<string>
}

function execText(
  execFileFn: typeof execFile,
  cmd: string,
  args: string[],
  options: { timeout: number; windowsHide?: boolean; env?: NodeJS.ProcessEnv },
): Promise<{ ok: boolean; stdout: string }> {
  return new Promise((resolve) => {
    execFileFn(cmd, args, options, (err, stdout) => {
      resolve({
        ok: !err,
        stdout: typeof stdout === 'string' ? stdout : String(stdout ?? ''),
      })
    })
  })
}

/**
 * Queries full capabilities (duplex support, PPD constraints, driver options)
 * for one printer queue on the current OS without installing drivers or
 * changing OS settings.
 */
export async function queryPrinterCapabilities(
  queue: string,
  deps: QueryPrinterCapabilitiesDeps = {},
): Promise<PrinterCapabilities> {
  const empty: PrinterCapabilities = {
    duplexSupported: false,
    supportedDuplexModes: ['simplex'],
    duplexMechanism: 'none',
    options: [],
  }
  if (!queue || queue.length > 128) return empty

  const platform = deps.platform ?? process.platform
  const execFileFn = deps.execFileFn ?? execFile
  const readFileFn = deps.readFileFn ?? ((p: string) => readFile(p, 'utf8'))

  if (platform === 'win32') {
    const script =
      'Add-Type -AssemblyName System.Drawing; ' +
      '$ps = [System.Drawing.Printing.PrinterSettings]::new(); ' +
      '$ps.PrinterName = $env:DTOFFICE_PRINTER_NAME; ' +
      '$sizes = @($ps.PaperSizes | ForEach-Object { $_.PaperName }); ' +
      '@{ valid = $ps.IsValid; canDuplex = $ps.CanDuplex; paperSizes = $sizes } | ConvertTo-Json -Compress'
    const res = await execText(
      execFileFn,
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-Command', script],
      {
        timeout: 3_500,
        windowsHide: true,
        env: { ...process.env, DTOFFICE_PRINTER_NAME: queue },
      },
    )
    const parsed = res.ok ? parseWindowsPrinterCapabilitiesJson(res.stdout) : null
    if (!parsed || !parsed.valid) return empty
    return {
      duplexSupported: parsed.canDuplex,
      supportedDuplexModes: parsed.canDuplex ? ['simplex', 'longEdge', 'shortEdge'] : ['simplex'],
      duplexMechanism: parsed.canDuplex ? 'win32' : 'none',
      ...(parsed.paperSizes.length > 0 ? { pageSizes: parsed.paperSizes } : {}),
      options: [],
    }
  }

  if (platform !== 'darwin' && platform !== 'linux') return empty
  if (!QUEUE_NAME_RE.test(queue)) return empty

  const lpoptionsCmd = platform === 'darwin' ? '/usr/bin/lpoptions' : 'lpoptions'
  const ipptoolCmd = platform === 'darwin' ? '/usr/bin/ipptool' : 'ipptool'
  const env = { ...process.env, LC_ALL: 'C', LANG: 'C' }

  const [lpRes, ppdText] = await Promise.all([
    execText(execFileFn, lpoptionsCmd, ['-p', queue, '-l'], { timeout: 3_000, env }),
    readFileFn(`/etc/cups/ppd/${queue}.ppd`).catch(() => ''),
  ])

  const allOptions = lpRes.ok ? parseLpOptions(lpRes.stdout) : []
  const constraints = ppdText ? parsePpdDuplexConstraints(ppdText) : undefined

  // Only query ipptool when lpoptions did not already expose PPD Duplex/CNDuplex
  const hasPpdDuplex = allOptions.some((g) => g.name === 'Duplex' || g.name === 'CNDuplex')
  let ippSides: PrintDuplex[] = []
  if (!hasPpdDuplex) {
    const ippRes = await execText(
      execFileFn,
      ipptoolCmd,
      [
        '-tv',
        `ipp://localhost/printers/${encodeURIComponent(queue)}`,
        'get-printer-attributes.test',
      ],
      { timeout: 3_000, env },
    )
    if (ippRes.ok) ippSides = parseIppSidesSupported(ippRes.stdout)
  }

  return detectCupsDuplexCapabilities(allOptions, ippSides, constraints)
}
