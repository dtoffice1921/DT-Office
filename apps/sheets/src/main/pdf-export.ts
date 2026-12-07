/// PDF export: renders the print HTML (laid out by the renderer) in a hidden
/// scripting-disabled window and writes webContents.printToPDF's output where
/// the save dialog points.

import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import { BrowserWindow, dialog } from 'electron'

import { isHeadlessMode, showSaveDialogWithMemory } from '@dtoffice/electron-utils'
import {
  buildStrictPrintCsp,
  hardenHiddenPrintWebContents,
  injectPrintCspMeta,
} from '@dtoffice/electron-utils/hidden-print-guard'

import { atomicWriteFile } from './atomic-write'
import { evenPageRanges, stitchPlan, type PageVariant } from './pdf-page-variants'
import { printOptionsFor } from './print-options'
import { printPdfViaCups, printToPdfOptionsFor } from '@dtoffice/electron-utils/print-cups'
import { printOutcome, resolveCupsDuplexJob } from '@dtoffice/electron-utils/print-job'

import type { IpcMainInvokeEvent, WebContents } from 'electron'
import type { PDFDocument } from 'pdf-lib'
import type {
  WorkbookExportPdfRequest,
  WorkbookExportPdfResult,
  WorkbookPrintResult,
} from '../shared/desktop-api'

export async function exportPdf(
  event: IpcMainInvokeEvent,
  request: WorkbookExportPdfRequest,
): Promise<WorkbookExportPdfResult> {
  const parent = BrowserWindow.fromWebContents(event.sender)
  const dialogOptions = {
    defaultPath: request.fileName,
    filters: [{ name: 'PDF', extensions: ['pdf'] }],
  }
  // Headless export has no dialog to authorize a path; the CLI already chose one.
  const selection =
    isHeadlessMode() && request.outPath
      ? { canceled: false as const, filePath: request.outPath }
      : await showSaveDialogWithMemory(dialog, parent, dialogOptions)
  if (selection.canceled || !selection.filePath) return { canceled: true }

  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-pdf-'))
  const htmlPath = join(workDir, 'print.html')
  const csp = buildStrictPrintCsp({ allowScripts: false, allowPublicHttps: false })
  const window = new BrowserWindow({
    show: false,
    webPreferences: {
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
      javascript: false,
    },
  })
  const guard = hardenHiddenPrintWebContents(window.webContents, {
    allowedSchemes: [],
    allowPublicHttps: false,
  })
  guard.updateTempDir(workDir)
  try {
    await writeFile(htmlPath, injectPrintCspMeta(request.html, csp), 'utf8')
    await window.loadFile(htmlPath)
    const pdf = await renderPdf(window.webContents, request)
    await atomicWriteFile(selection.filePath, pdf)
    return { canceled: false, path: selection.filePath }
  } finally {
    guard.dispose()
    if (!window.isDestroyed()) window.destroy()
    await rm(workDir, { recursive: true, force: true })
  }
}

const NAMED_PAGE_SIZES_IN: Record<string, { readonly width: number; readonly height: number }> = {
  A3: { width: 11.69, height: 16.54 },
  A4: { width: 8.27, height: 11.69 },
  A5: { width: 5.83, height: 8.27 },
  Legal: { width: 8.5, height: 14 },
  Letter: { width: 8.5, height: 11 },
  Tabloid: { width: 11, height: 17 },
}

/// Print: the same laid-out HTML in a hidden window, handed to the system
/// print dialog with the sheet's page setup preselected. Header / footer
/// templates are a printToPDF feature; the dialog's own header option stands
/// in for them.
export async function printWorkbook(
  event: IpcMainInvokeEvent,
  request: WorkbookExportPdfRequest,
): Promise<WorkbookPrintResult> {
  const owner = BrowserWindow.fromWebContents(event.sender)
  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-print-'))
  const htmlPath = join(workDir, 'print.html')
  const csp = buildStrictPrintCsp({ allowScripts: false, allowPublicHttps: false })
  const window = new BrowserWindow({
    show: false,
    ...(owner && !owner.isDestroyed() ? { parent: owner } : {}),
    // Chromium attaches the native Windows print dialog to the printed window;
    // a hidden owner hides the dialog too, so Windows gets a real one
    ...(process.platform === 'win32' && request.deviceName === undefined
      ? { width: 900, height: 700, autoHideMenuBar: true, closable: false, skipTaskbar: true }
      : {}),
    webPreferences: {
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
      javascript: false,
    },
  })
  const guard = hardenHiddenPrintWebContents(window.webContents, {
    allowedSchemes: [],
    allowPublicHttps: false,
  })
  guard.updateTempDir(workDir)
  try {
    await writeFile(htmlPath, injectPrintCspMeta(request.html, csp), 'utf8')
    await window.loadFile(htmlPath)
    if (process.platform === 'win32' && request.deviceName === undefined) {
      window.show()
      window.focus()
    }
    const printOpts = printOptionsFor(request)
    // A named printer prints silently, and Chromium's silent print on macOS
    // can drop the job outright — no queue entry, no callback error
    // (genoffice#2347). Route through CUPS instead: printToPDF bakes the
    // pages at the request's paper size and margins (print() takes CSS
    // pixels and microns, printToPDF inches), and lp spools a real,
    // diagnosable job.
    if (process.platform === 'darwin' && printOpts.silent) {
      const pageSizeIn =
        typeof request.pageSize === 'string'
          ? NAMED_PAGE_SIZES_IN[request.pageSize]
          : request.pageSize
      const resolved = await resolveCupsDuplexJob({
        silent: true,
        ...(printOpts.deviceName !== undefined ? { deviceName: printOpts.deviceName } : {}),
        ...(printOpts.copies !== undefined ? { copies: printOpts.copies } : {}),
        ...(printOpts.collate !== undefined ? { collate: printOpts.collate } : {}),
        ...(request.duplex !== undefined ? { duplexMode: request.duplex } : {}),
        ...(request.driverOptions !== undefined ? { driverOptions: request.driverOptions } : {}),
        ...(pageSizeIn ? { pageSizeIn } : {}),
      })
      if (!resolved.ok) return resolved
      const printed = await window.webContents.printToPDF({
        ...printToPdfOptionsFor({
          marginsIn: request.margins,
          landscape: request.landscape,
          scale: request.scale,
        }),
        // named sizes ('A4') and inch sizes both go through as-is; sheets
        // declare their own @page, so a mixed job keeps each sheet's paper
        pageSize: request.pageSize,
        preferCSSPageSize: true,
      })
      return printPdfViaCups(printed, resolved.job)
    }
    const outcome = await new Promise<{ success: boolean; failureReason: string }>((resolve) => {
      window.webContents.print(printOpts, (success, failureReason) =>
        resolve({ success, failureReason }),
      )
    })
    const result = printOutcome(outcome.success, outcome.failureReason, Boolean(printOpts.silent))
    return result.ok
      ? { ok: true }
      : { ok: false, ...(result.error ? { error: result.error } : {}) }
  } catch (error: unknown) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) }
  } finally {
    guard.dispose()
    if (!window.isDestroyed()) window.destroy()
    await rm(workDir, { recursive: true, force: true })
  }
}

interface TemplatePair {
  readonly headerTemplate?: string | undefined
  readonly footerTemplate?: string | undefined
}

/// One printToPDF pass; `pageRanges` undefined prints every page. Chromium
/// falls back to its own date/title header when a template is missing, so
/// both templates are always passed once headers/footers are shown.
async function printPass(
  contents: WebContents,
  request: WorkbookExportPdfRequest,
  templates: TemplatePair | undefined,
  pageRanges?: string,
): Promise<Buffer> {
  return contents.printToPDF({
    landscape: request.landscape,
    pageSize: request.pageSize,
    margins: request.margins,
    scale: request.scale,
    // Pages declare their own paper via @page (a job may mix sheets with
    // different sizes or orientations).
    preferCSSPageSize: true,
    printBackground: true,
    ...(pageRanges === undefined ? {} : { pageRanges }),
    ...(templates
      ? {
          displayHeaderFooter: true,
          headerTemplate: templates.headerTemplate ?? '<span></span>',
          footerTemplate: templates.footerTemplate ?? '<span></span>',
        }
      : {}),
  })
}

/// Chromium prints one header/footer template pair for every page. Excel's
/// differentFirst / differentOddEven need extra passes — page 1 with the
/// first-page templates, the even pages with the even ones — stitched into
/// the odd-page print by page index (pdf-lib). Without variants the odd pass
/// is the whole export (single-pass fast path).
async function renderPdf(
  contents: WebContents,
  request: WorkbookExportPdfRequest,
): Promise<Buffer> {
  const oddTemplates: TemplatePair | undefined =
    request.headerTemplate !== undefined || request.footerTemplate !== undefined
      ? { headerTemplate: request.headerTemplate, footerTemplate: request.footerTemplate }
      : undefined
  const flags = {
    hasFirst: request.firstPage !== undefined,
    hasEven: request.evenPages !== undefined,
  }
  const showHeaderFooter = oddTemplates !== undefined || flags.hasFirst || flags.hasEven
  const odd = await printPass(
    contents,
    request,
    showHeaderFooter ? (oddTemplates ?? {}) : undefined,
  )
  if (!flags.hasFirst && !flags.hasEven) return odd

  const { PDFDocument: PdfDocument } = await import('pdf-lib')
  const oddDocument = await PdfDocument.load(odd)
  const total = oddDocument.getPageCount()
  const passes: Partial<Record<PageVariant, PDFDocument>> = { odd: oddDocument }
  if (request.firstPage !== undefined && total >= 1) {
    const first = await printPass(contents, request, request.firstPage, '1')
    passes.first = await PdfDocument.load(first)
  }
  const evenRanges = evenPageRanges(total)
  if (request.evenPages !== undefined && evenRanges !== '') {
    const even = await printPass(contents, request, request.evenPages, evenRanges)
    passes.even = await PdfDocument.load(even)
  }
  const merged = await PdfDocument.create()
  for (const step of stitchPlan(total, flags)) {
    // A pass that came back with fewer pages than planned (Chromium and
    // pdf-lib disagreeing about a range) falls back to the odd print of
    // that page rather than failing the export.
    const source = passes[step.source]
    const [page] =
      source !== undefined && step.index < source.getPageCount()
        ? await merged.copyPages(source, [step.index])
        : await merged.copyPages(oddDocument, [step.page - 1])
    if (page) merged.addPage(page)
  }
  return Buffer.from(await merged.save())
}
