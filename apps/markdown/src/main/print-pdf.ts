import { rm } from 'node:fs/promises'
import { BrowserWindow } from 'electron'
import { loadPrintHtml } from '@genoffice/electron-utils'
import {
  buildStrictPrintCsp,
  hardenHiddenPrintWebContents,
  injectPrintCspMeta,
} from '@genoffice/electron-utils/hidden-print-guard'

/** Shared pagination for PDF and PNG export; waits for fonts & decoded images before printing. */
export async function printMarkdownPdf(html: string): Promise<Buffer> {
  const csp = buildStrictPrintCsp({
    allowScripts: false,
    allowPublicHttps: true,
    assetSchemes: ['md-asset:', 'genoffice-app:'],
  })
  const printWin = new BrowserWindow({
    show: false,
    webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false },
  })
  const guard = hardenHiddenPrintWebContents(printWin.webContents, {
    allowedSchemes: ['md-asset:', 'genoffice-app:'],
    allowPublicHttps: true,
  })
  let tempDir: string | undefined
  try {
    ;({ tempDir } = await loadPrintHtml(
      printWin,
      injectPrintCspMeta(html, csp),
      'print.html',
      'genoffice-md-print-',
      guard.updateTempDir,
    ))
    return await printWin.webContents.printToPDF({
      pageSize: 'A4',
      printBackground: true,
      margins: { top: 0.6, bottom: 0.6, left: 0.6, right: 0.6 },
    })
  } finally {
    guard.dispose()
    if (!printWin.isDestroyed()) printWin.destroy()
    if (tempDir) await rm(tempDir, { recursive: true, force: true })
  }
}
