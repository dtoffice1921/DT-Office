import { rm } from 'node:fs/promises'
import { BrowserWindow } from 'electron'
import { loadPrintHtml } from '@genoffice/electron-utils'

/** Shared pagination for PDF and PNG export; waits for fonts & decoded images before printing. */
export async function printMarkdownPdf(html: string): Promise<Buffer> {
  const printWin = new BrowserWindow({
    show: false,
    webPreferences: { sandbox: true },
  })
  let tempDir: string | undefined
  try {
    ;({ tempDir } = await loadPrintHtml(printWin, html, 'print.html', 'genoffice-md-print-'))
    return await printWin.webContents.printToPDF({
      pageSize: 'A4',
      printBackground: true,
      margins: { top: 0.6, bottom: 0.6, left: 0.6, right: 0.6 },
    })
  } finally {
    if (!printWin.isDestroyed()) printWin.destroy()
    if (tempDir) await rm(tempDir, { recursive: true, force: true })
  }
}
