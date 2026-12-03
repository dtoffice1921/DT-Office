/**
 * Pure printer selection, capability, and duplex constraint logic shared by main,
 * preload, and renderer code (zero Node dependencies so renderer bundles can import it).
 */

export type PrintDuplex = 'simplex' | 'longEdge' | 'shortEdge'

export interface PrinterOption {
  name: string
  /** Driver's own display name (locale data, not a UI string). */
  translation: string
  values: string[]
  defaultValue?: string | undefined
}

export type DuplexMechanism = 'cups-sides' | 'cups-cnduplex' | 'win32' | 'none'

export interface DuplexConstraints {
  /** Paper size option values (e.g. 'A5', 'Envelope_C5') that forbid duplex. */
  disabledPageSizes: string[]
  /** Media type option values (e.g. 'ohp', 'LABELS', 'Envelope') that forbid duplex. */
  disabledMediaTypes: string[]
}

export interface PrinterCapabilities {
  /** Whether the selected printer/driver advertises 2-sided printing. */
  duplexSupported: boolean
  /** Duplex modes supported by the driver ('simplex' always included when valid). */
  supportedDuplexModes: PrintDuplex[]
  /** How duplex is passed to the OS print system. */
  duplexMechanism: DuplexMechanism
  /** Driver/PPD rules disabling duplex for certain paper sizes or media types. */
  duplexConstraints?: DuplexConstraints | undefined
  /** Page sizes advertised by the driver (when reported). */
  pageSizes?: string[] | undefined
  /** Default page size advertised by the driver (when reported). */
  defaultPageSize?: string | undefined
  /** Driver option groups to display in the print dialog (quality, color, media type). */
  options: PrinterOption[]
}

export interface PrinterInfo {
  name: string
  displayName: string
  /** True when this queue is currently the OS default printer. */
  isDefault?: boolean | undefined
  /** False when the OS reports the queue as offline, disabled, or unavailable. */
  available?: boolean | undefined
}

export interface PrinterInventory {
  printers: PrinterInfo[]
  /** Current OS default printer name, or null when no default is configured. */
  defaultPrinterName: string | null
  /** True when the OS default printer exists in `printers` and is available. */
  defaultPrinterAvailable: boolean
}

export type PrinterNoticeKind =
  | 'none'
  | 'no-default'
  | 'default-unavailable'
  | 'no-printers'

export interface PrinterSelectionState {
  /** Printer name to preselect in the dialog ('' = none selected yet). */
  selectedDevice: string
  noticeKind: PrinterNoticeKind
  /** Name of the configured OS default printer when it is unavailable. */
  unavailableDefaultName?: string | undefined
}

export type DuplexUnavailableReason =
  | 'ok'
  | 'printer-unsupported'
  | 'paper-size-unsupported'
  | 'media-type-unsupported'

export interface DuplexAvailability {
  allowed: boolean
  reason: DuplexUnavailableReason
  /** Name of the unsupported paper size or media type when applicable. */
  detail?: string | undefined
}

/**
 * Picks the initial printer selection when the Print dialog opens:
 * - Preselects the OS default printer when configured and available.
 * - Leaves selection empty and surfaces a clear notice when no default is
 *   configured, no printers exist, or the OS default is unavailable.
 */
export function resolvePrinterSelection(inventory: PrinterInventory): PrinterSelectionState {
  const { printers, defaultPrinterName, defaultPrinterAvailable } = inventory
  if (defaultPrinterName && defaultPrinterAvailable) {
    const matched = printers.find((p) => p.name === defaultPrinterName && p.available !== false)
    if (matched) {
      return { selectedDevice: matched.name, noticeKind: 'none' }
    }
  }
  if (defaultPrinterName) {
    return {
      selectedDevice: '',
      noticeKind: 'default-unavailable',
      unavailableDefaultName: defaultPrinterName,
    }
  }
  if (printers.length === 0) {
    return { selectedDevice: '', noticeKind: 'no-printers' }
  }
  return { selectedDevice: '', noticeKind: 'no-default' }
}

/**
 * Reconciles a refreshed printer list against an already-open dialog:
 * keeps the system-dialog choice or a user-selected available printer if it
 * still exists, otherwise re-applies `resolvePrinterSelection`.
 */
export function refreshPrinterSelection(
  inventory: PrinterInventory,
  currentDevice: string,
  systemDialogSentinel: string,
): PrinterSelectionState {
  const base = resolvePrinterSelection(inventory)
  if (currentDevice === systemDialogSentinel) {
    return { ...base, selectedDevice: systemDialogSentinel }
  }
  if (currentDevice) {
    const kept = inventory.printers.find(
      (p) => p.name === currentDevice && p.available !== false,
    )
    if (kept) {
      return { ...base, selectedDevice: kept.name }
    }
  }
  return base
}

const STANDARD_PAPERS_IN: ReadonlyArray<{
  readonly names: readonly string[]
  readonly w: number
  readonly h: number
}> = [
  { names: ['Letter'], w: 8.5, h: 11.0 },
  { names: ['Legal'], w: 8.5, h: 14.0 },
  { names: ['Executive'], w: 7.25, h: 10.5 },
  { names: ['Tabloid'], w: 11.0, h: 17.0 },
  { names: ['A3'], w: 11.69, h: 16.54 },
  { names: ['A4'], w: 8.27, h: 11.69 },
  { names: ['A5'], w: 5.83, h: 8.27 },
  { names: ['B4', 'ISOB4'], w: 9.84, h: 13.9 },
  { names: ['B5'], w: 7.17, h: 10.12 },
  { names: ['ISOB5'], w: 6.93, h: 9.84 },
  { names: ['16K'], w: 7.68, h: 10.63 },
  { names: ['Index_3x5'], w: 3.0, h: 5.0 },
  { names: ['Monarch'], w: 3.875, h: 7.5 },
  { names: ['Com10'], w: 4.125, h: 9.5 },
  { names: ['dl_envelope', 'EnvDL'], w: 4.33, h: 8.66 },
  { names: ['Envelope_C5', 'EnvC5'], w: 6.38, h: 9.02 },
]

/**
 * Maps physical sheet dimensions in inches (orientation-agnostic) to a
 * standard driver/PPD paper name, preferring a match in `availableSizes`.
 */
export function matchStandardPageSize(
  widthIn: number,
  heightIn: number,
  availableSizes?: readonly string[],
): string | null {
  if (!(widthIn > 0) || !(heightIn > 0) || !Number.isFinite(widthIn) || !Number.isFinite(heightIn)) {
    return null
  }
  const shortSide = Math.min(widthIn, heightIn)
  const longSide = Math.max(widthIn, heightIn)
  const tol = 0.2
  for (const spec of STANDARD_PAPERS_IN) {
    if (Math.abs(shortSide - spec.w) <= tol && Math.abs(longSide - spec.h) <= tol) {
      if (availableSizes && availableSizes.length > 0) {
        for (const candidate of spec.names) {
          const hit = availableSizes.find((s) => s.toLowerCase() === candidate.toLowerCase())
          if (hit) return hit
        }
      }
      return spec.names[0]!
    }
  }
  return availableSizes?.some((s) => s === 'Custom' || s.startsWith('Custom.')) ? 'Custom' : null
}

const CROSS_FIT_PAPERS: ReadonlySet<string> = new Set(['A4', 'Letter'])

function normalizeStandardPaperName(name: string): string | null {
  const cleaned = name.trim().replace(/_MAX$/i, '').toLowerCase()
  if (!cleaned) return null
  for (const spec of STANDARD_PAPERS_IN) {
    if (spec.names.some((candidate) => candidate.toLowerCase() === cleaned)) {
      return spec.names[0]!
    }
  }
  return null
}

/**
 * Returns the printer queue's default paper dimensions in inches (portrait short × long)
 * when printing a Letter document on an A4-default queue (or vice versa) via CUPS, so the
 * PDF can be placed top-aligned onto the physical sheet instead of letting printer filters
 * bottom-align Letter on A4 and push the top margin down.
 */
export function targetPrinterPaperIn(
  docSizeIn: { readonly width: number; readonly height: number },
  defaultPageSize?: string | null,
): { readonly width: number; readonly height: number } | null {
  if (!defaultPageSize) return null
  const docPaper = matchStandardPageSize(docSizeIn.width, docSizeIn.height)
  const printerPaper = normalizeStandardPaperName(defaultPageSize)
  if (!docPaper || !printerPaper || docPaper === printerPaper) return null
  if (!CROSS_FIT_PAPERS.has(docPaper) || !CROSS_FIT_PAPERS.has(printerPaper)) return null
  const spec = STANDARD_PAPERS_IN.find((p) => p.names[0] === printerPaper)
  return spec ? { width: spec.w, height: spec.h } : null
}

function matchesConstrainedValue(selected: string, disabledList: readonly string[]): boolean {
  const norm = selected.trim().toLowerCase()
  if (!norm) return false
  return disabledList.some((entry) => {
    const d = entry.trim().toLowerCase()
    return d === norm || d === `${norm}_max`
  })
}

/**
 * Checks whether 2-sided printing is supported for the combination of the
 * selected printer, paper size, and paper/media type.
 */
export function isDuplexAllowedForSelection(
  capabilities: PrinterCapabilities | null,
  selectedPageSize?: string | null,
  selectedMediaType?: string | null,
): DuplexAvailability {
  if (!capabilities || !capabilities.duplexSupported) {
    return { allowed: false, reason: 'printer-unsupported' }
  }
  const constraints = capabilities.duplexConstraints
  if (constraints) {
    if (selectedPageSize && matchesConstrainedValue(selectedPageSize, constraints.disabledPageSizes)) {
      return { allowed: false, reason: 'paper-size-unsupported', detail: selectedPageSize }
    }
    if (
      selectedMediaType &&
      matchesConstrainedValue(selectedMediaType, constraints.disabledMediaTypes)
    ) {
      return { allowed: false, reason: 'media-type-unsupported', detail: selectedMediaType }
    }
  }
  return { allowed: true, reason: 'ok' }
}
