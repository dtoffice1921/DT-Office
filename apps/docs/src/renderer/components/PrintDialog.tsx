/**
 * Print dialog modeled on Word's print sheet (same pattern as the slides app):
 * live page preview on the left (a scaled clone of the pagination-preview page
 * that will actually print), printer/copies/duplex and range options on the
 * right (a chosen printer prints silently; "System print dialog" defers to the OS). "Print" hides the
 * unselected .pv-page sheets via pv-print-skip and hands the preview pages to
 * the system print dialog.
 *
 * The pagination preview must be mounted (the App opens it, visually hidden,
 * when the dialog opens): its .pv-page boxes are both the print source and the
 * preview source, so what the dialog shows is exactly what prints.
 */
import { useCallback, useEffect, useRef, useState } from 'react'
import {
  isDuplexAllowedForSelection,
  matchStandardPageSize,
  refreshPrinterSelection,
  resolvePrinterSelection,
  type PrinterCapabilities,
  type PrinterNoticeKind,
} from '@dtoffice/electron-utils/print-selection'
import type { PrintDuplex, PrintPaper, PrinterInfo } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { parsePrintRange } from '../print-range'
import { clearPrintZoom, setPrintZoom } from '../print-zoom'
import { ensureImagesLoaded } from '../file-actions'

type RangeMode = 'all' | 'current' | 'custom'

const SYSTEM_DIALOG = '\u0000system-dialog'
const DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']

const pvPages = (): HTMLElement[] => [
  ...document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page'),
]

/** The document's own paper in twips, read off the first preview sheet: the
 * pagination slices pages at the section geometry (96 px per inch), so the
 * sheet's layout box maps back 1:1. `offsetWidth`/`offsetHeight` ignore the
 * preview's visual zoom. Null when no sheet exists yet — the CUPS route then
 * keeps Chromium's default paper rather than printing a wrong size. */
function paperOfPreview(): PrintPaper | undefined {
  const page = pvPages()[0]
  if (!page) return undefined
  const w = page.offsetWidth
  const h = page.offsetHeight
  if (!(w > 0) || !(h > 0)) return undefined
  return { widthTwips: Math.round(w * 15), heightTwips: Math.round(h * 15) }
}

export function PrintDialog({
  onClose,
  setStatus,
}: {
  onClose: () => void
  setStatus: (s: string) => void
}) {
  const { t } = useI18n()
  const [pageCount, setPageCount] = useState(0)
  const [page, setPage] = useState(0)
  const [rangeMode, setRangeMode] = useState<RangeMode>('all')
  const [customRange, setCustomRange] = useState('')
  const [printing, setPrinting] = useState(false)
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [printersLoaded, setPrintersLoaded] = useState(false)
  const [deviceName, setDeviceName] = useState('')
  const [printerNotice, setPrinterNotice] = useState<{
    kind: PrinterNoticeKind
    unavailableName?: string
  }>({ kind: 'none' })
  const [copies, setCopies] = useState(1)
  const [collate, setCollate] = useState(true)
  const [duplex, setDuplex] = useState<PrintDuplex>('simplex')
  const [capabilities, setCapabilities] = useState<PrinterCapabilities | null>(null)
  const [capabilitiesLoaded, setCapabilitiesLoaded] = useState(false)
  const [driverPicks, setDriverPicks] = useState<Record<string, string>>({})
  const systemDialog = deviceName === SYSTEM_DIALOG
  const paneRef = useRef<HTMLDivElement | null>(null)
  const hostRef = useRef<HTMLDivElement | null>(null)
  const printerReqRef = useRef(0)
  const capsReqRef = useRef(0)
  const deviceNameRef = useRef(deviceName)
  deviceNameRef.current = deviceName

  // The pagination preview measures and slices asynchronously; poll until the
  // .pv-page count is stable (and keep tracking it, e.g. re-slices on resize).
  useEffect(() => {
    let last = -1
    const timer = window.setInterval(() => {
      const n = pvPages().length
      if (n > 0 && n === last) setPageCount(n)
      last = n
    }, 250)
    return () => window.clearInterval(timer)
  }, [])

  const loadCapabilities = useCallback(async (queue: string) => {
    const req = ++capsReqRef.current
    if (!queue || queue === SYSTEM_DIALOG) {
      setCapabilities(null)
      setCapabilitiesLoaded(true)
      setDriverPicks({})
      return
    }
    setCapabilitiesLoaded(false)
    try {
      const caps = await window.desktop.printerCapabilities(queue)
      if (req !== capsReqRef.current) return
      setCapabilities(caps)
      const defaults: Record<string, string> = {}
      for (const opt of caps.options) {
        if (opt.defaultValue) defaults[opt.name] = opt.defaultValue
      }
      setDriverPicks((prev) => {
        const next: Record<string, string> = { ...defaults }
        for (const opt of caps.options) {
          const prevVal = prev[opt.name]
          if (prevVal && opt.values.includes(prevVal)) next[opt.name] = prevVal
        }
        return next
      })
      setCapabilitiesLoaded(true)
    } catch {
      if (req !== capsReqRef.current) return
      setCapabilities(null)
      setDriverPicks({})
      setCapabilitiesLoaded(true)
    }
  }, [])

  const loadPrinters = useCallback(
    async (preserveSelection: boolean) => {
      const req = ++printerReqRef.current
      try {
        const inv = await window.desktop.listPrinters()
        if (req !== printerReqRef.current) return
        setPrinters(inv.printers)
        const sel = preserveSelection
          ? refreshPrinterSelection(inv, deviceNameRef.current, SYSTEM_DIALOG)
          : resolvePrinterSelection(inv)
        setDeviceName(sel.selectedDevice)
        setPrinterNotice({
          kind: sel.noticeKind,
          unavailableName: sel.unavailableDefaultName,
        })
        setPrintersLoaded(true)
        if (
          preserveSelection &&
          sel.selectedDevice &&
          sel.selectedDevice === deviceNameRef.current
        ) {
          void loadCapabilities(sel.selectedDevice)
        }
      } catch {
        if (req !== printerReqRef.current) return
        setPrinters([])
        setDeviceName('')
        setPrinterNotice({ kind: 'no-printers' })
        setPrintersLoaded(true)
      }
    },
    [loadCapabilities],
  )

  useEffect(() => {
    void loadPrinters(false)
    return () => {
      printerReqRef.current += 1
      capsReqRef.current += 1
    }
  }, [loadPrinters])

  useEffect(() => {
    void loadCapabilities(deviceName)
  }, [deviceName, loadCapabilities])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose])

  const current = Math.min(page, Math.max(0, pageCount - 1))
  const ready = pageCount > 0

  /** 0-based page indices selected by the range options (null = invalid custom range) */
  const selected: number[] | null =
    rangeMode === 'all'
      ? Array.from({ length: pageCount }, (_x, i) => i)
      : rangeMode === 'current'
        ? [current]
        : parsePrintRange(customRange, pageCount)
  const rangeInvalid = rangeMode === 'custom' && selected === null

  /** Scale the cloned page so the whole sheet fits the preview pane (Word-style single-page fit) */
  const applyZoom = useCallback(() => {
    const pane = paneRef.current
    const host = hostRef.current
    const pageEl = host?.firstElementChild as HTMLElement | null
    if (!pane || !host || !pageEl) return
    host.style.zoom = '1'
    const w = pageEl.offsetWidth
    const h = pageEl.offsetHeight
    if (w > 0 && h > 0) {
      host.style.zoom = String(Math.min((pane.clientWidth - 36) / w, (pane.clientHeight - 36) / h))
    }
  }, [])

  // Show one printed sheet at a time: clone the selected .pv-page (styles apply
  // in-document, so the clone renders identically) and fit it to the pane.
  useEffect(() => {
    const host = hostRef.current
    if (!host) return
    host.replaceChildren()
    const src = pvPages()[current]
    if (!src) return
    const clone = src.cloneNode(true) as HTMLElement
    clone.classList.remove('pv-print-skip')
    clone.querySelector('.pv-pageno')?.remove()
    host.appendChild(clone)
    applyZoom()
  }, [pageCount, current, applyZoom])

  // `ready` in the deps: the pane only mounts once pages exist, so the observer
  // must (re)attach after the first pageCount update, not just on dialog mount
  useEffect(() => {
    const pane = paneRef.current
    if (!pane) return
    const ro = new ResizeObserver(applyZoom)
    ro.observe(pane)
    return () => ro.disconnect()
  }, [applyZoom, ready])

  const previewPaper = paperOfPreview()
  const matchedPageSize = previewPaper
    ? matchStandardPageSize(
        previewPaper.widthTwips / 1440,
        previewPaper.heightTwips / 1440,
        capabilities?.pageSizes,
      )
    : (capabilities?.defaultPageSize ?? null)
  const mediaOpt = capabilities?.options.find((o) => o.name === 'MediaType')
  const selectedMediaType = mediaOpt
    ? (driverPicks['MediaType'] ?? mediaOpt.defaultValue ?? null)
    : null
  const duplexAvailability =
    !systemDialog && deviceName !== '' && capabilitiesLoaded
      ? isDuplexAllowedForSelection(capabilities, matchedPageSize, selectedMediaType)
      : { allowed: false, reason: 'printer-unsupported' as const }
  const duplexAllowed =
    !systemDialog && deviceName !== '' && capabilitiesLoaded && duplexAvailability.allowed
  const availableDuplexModes = DUPLEX_MODES.filter(
    (m) =>
      m === 'simplex' ||
      (duplexAllowed && (capabilities?.supportedDuplexModes.includes(m) ?? false)),
  )
  const effectiveDuplex: PrintDuplex =
    duplexAllowed && availableDuplexModes.includes(duplex) ? duplex : 'simplex'

  const doPrint = async () => {
    const els = pvPages()
    if (!selected || selected.length === 0 || printing || !printersLoaded || !deviceName) return
    const sel = new Set(selected)
    setPrinting(true)
    // pv-print-skip only takes effect in the print stylesheet: the on-screen
    // (hidden) preview keeps its layout while unselected sheets don't print.
    els.forEach((el, i) => el.classList.toggle('pv-print-skip', !sel.has(i)))
    await ensureImagesLoaded(els.filter((_, i) => sel.has(i)))
    const scale = setPrintZoom('printer')
    const pickedDriverOptions = (capabilities?.options ?? [])
      .map((opt) => {
        const val = driverPicks[opt.name] ?? opt.defaultValue
        return val ? { name: opt.name, value: val } : null
      })
      .filter((entry): entry is { name: string; value: string } => entry !== null)
    try {
      const r = await window.desktop.print(
        scale,
        systemDialog
          ? { deviceName: null }
          : {
              deviceName,
              copies,
              collate,
              duplex: effectiveDuplex,
              ...(pickedDriverOptions.length > 0 ? { driverOptions: pickedDriverOptions } : {}),
            },
        previewPaper,
      )
      if (r.ok) {
        onClose()
        return
      }
      if (r.error) setStatus(t('appPrintFailed', { error: r.error }))
      // not ok without an error = canceled in the system dialog: keep the dialog open
    } finally {
      clearPrintZoom()
      els.forEach((el) => el.classList.remove('pv-print-skip'))
      setPrinting(false)
    }
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal print-dialog" onClick={(e) => e.stopPropagation()}>
        <h2>{t('appPrintTitle')}</h2>
        <div className="print-dialog-body">
          <div className="print-preview-pane">
            {ready ? (
              <>
                <div className="print-preview-page" ref={paneRef}>
                  <div className="print-preview-zoom" ref={hostRef} />
                </div>
                <div className="print-preview-nav">
                  <button
                    aria-label={t('appPrintPrevPage')}
                    title={t('appPrintPrevPage')}
                    disabled={current <= 0}
                    onClick={() => setPage(current - 1)}
                  >
                    ‹
                  </button>
                  <span>
                    {current + 1} / {pageCount}
                  </span>
                  <button
                    aria-label={t('appPrintNextPage')}
                    title={t('appPrintNextPage')}
                    disabled={current >= pageCount - 1}
                    onClick={() => setPage(current + 1)}
                  >
                    ›
                  </button>
                </div>
              </>
            ) : (
              <div className="print-preview-empty">{t('appPrintRendering')}</div>
            )}
          </div>
          <div className="print-options">
            <fieldset>
              <legend>{t('appPrintPrinter')}</legend>
              <div className="print-printer-row">
                <select
                  className="print-select"
                  value={deviceName}
                  onChange={(e) => setDeviceName(e.target.value)}
                >
                  {deviceName === '' && (
                    <option value="" disabled>
                      {t('appPrintSelectPrinter')}
                    </option>
                  )}
                  {printers.map((p) => {
                    const tags = [
                      p.isDefault ? t('appPrintDefaultBadge') : null,
                      p.available === false ? t('appPrintUnavailableTag') : null,
                    ].filter(Boolean)
                    return (
                      <option key={p.name} value={p.name}>
                        {tags.length > 0 ? `${p.displayName} (${tags.join(', ')})` : p.displayName}
                      </option>
                    )
                  })}
                  <option value={SYSTEM_DIALOG}>{t('appPrintSystemDialog')}</option>
                </select>
                <button
                  type="button"
                  className="print-refresh-btn"
                  aria-label={t('appPrintRefreshPrinters')}
                  title={t('appPrintRefreshPrinters')}
                  onClick={() => void loadPrinters(true)}
                >
                  ↻
                </button>
              </div>
              {printerNotice.kind !== 'none' && (
                <div className="print-printer-notice" role="status">
                  {printerNotice.kind === 'default-unavailable'
                    ? t('appPrintDefaultPrinterUnavailable', {
                        name: printerNotice.unavailableName ?? '',
                      })
                    : printerNotice.kind === 'no-default'
                      ? t('appPrintNoDefaultPrinter')
                      : t('appPrintNoPrinters')}
                </div>
              )}
              <label className="print-field">
                <span>{t('appPrintCopies')}</span>
                <input
                  type="number"
                  className="print-copies"
                  min={1}
                  max={999}
                  value={copies}
                  disabled={systemDialog}
                  onChange={(e) =>
                    setCopies(Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)))
                  }
                />
              </label>
              <label className="print-radio">
                <input
                  type="checkbox"
                  checked={collate}
                  disabled={systemDialog || copies < 2}
                  onChange={(e) => setCollate(e.target.checked)}
                />
                {t('appPrintCollate')}
              </label>
              <label className="print-field">
                <span>{t('appPrintDuplex')}</span>
                <select
                  className="print-select"
                  value={effectiveDuplex}
                  disabled={systemDialog || !duplexAllowed}
                  onChange={(e) => setDuplex(e.target.value as PrintDuplex)}
                >
                  {availableDuplexModes.map((m) => (
                    <option key={m} value={m}>
                      {t(
                        m === 'simplex'
                          ? 'appPrintDuplexOff'
                          : m === 'longEdge'
                            ? 'appPrintDuplexLong'
                            : 'appPrintDuplexShort',
                      )}
                    </option>
                  ))}
                </select>
              </label>
              {!systemDialog &&
                deviceName !== '' &&
                capabilitiesLoaded &&
                !duplexAvailability.allowed && (
                  <div className="print-duplex-notice" role="status">
                    {duplexAvailability.reason === 'paper-size-unsupported'
                      ? t('appPrintDuplexPaperUnsupported', {
                          size: duplexAvailability.detail ?? '',
                        })
                      : duplexAvailability.reason === 'media-type-unsupported'
                        ? t('appPrintDuplexMediaUnsupported', {
                            type: duplexAvailability.detail ?? '',
                          })
                        : t('appPrintDuplexPrinterUnsupported')}
                  </div>
                )}
              {!systemDialog &&
                capabilities?.options.map((opt) => (
                  <label className="print-field" key={opt.name}>
                    <span>{opt.translation || opt.name}</span>
                    <select
                      className="print-select"
                      value={driverPicks[opt.name] ?? opt.defaultValue ?? ''}
                      onChange={(e) =>
                        setDriverPicks((prev) => ({ ...prev, [opt.name]: e.target.value }))
                      }
                    >
                      {!opt.defaultValue && !(driverPicks[opt.name] ?? '') && (
                        <option value="">—</option>
                      )}
                      {opt.values.map((v) => (
                        <option key={v} value={v}>
                          {v}
                        </option>
                      ))}
                    </select>
                  </label>
                ))}
            </fieldset>
            <fieldset>
              <legend>{t('appPrintRange')}</legend>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'all'}
                  onChange={() => setRangeMode('all')}
                />
                {t('appPrintRangeAll')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'current'}
                  onChange={() => setRangeMode('current')}
                />
                {t('appPrintRangeCurrent')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'custom'}
                  onChange={() => setRangeMode('custom')}
                />
                {t('appPrintRangeCustom')}
              </label>
              <input
                type="text"
                className={`print-range-input ${rangeInvalid ? 'invalid' : ''}`}
                placeholder={t('appPrintRangeHint')}
                value={customRange}
                disabled={rangeMode !== 'custom'}
                onFocus={() => setRangeMode('custom')}
                onChange={(e) => setCustomRange(e.target.value)}
              />
            </fieldset>
            <div className="print-page-count">
              {ready && selected && selected.length > 0
                ? t('appPrintPageCount', { n: selected.length })
                : ''}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button
            className="primary"
            disabled={
              !ready ||
              !selected ||
              selected.length === 0 ||
              printing ||
              !printersLoaded ||
              !deviceName
            }
            onClick={() => void doPrint()}
          >
            {printing ? t('appPrintProgress') : t('appPrintTitle')}
          </button>
        </div>
      </div>
    </div>
  )
}
