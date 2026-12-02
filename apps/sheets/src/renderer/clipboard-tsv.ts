/**
 * Clipboard plain-text interop. Univer's copy joins raw cell text with
 * tabs — booleans land as 1/0 and embedded newlines go out unquoted (as bare
 * \r), so Excel/Numbers/scripts mis-parse the paste. Wrap the clipboard
 * service's content generation and rebuild the plain slice with Excel's TSV
 * conventions: TRUE/FALSE for booleans, CSV-style quoting for fields carrying
 * tabs/newlines/quotes, newlines normalized to \n.
 */
import {
  CellModeEnum,
  CellValueType,
  IUniverInstanceService,
  extractPureTextFromCell,
  type ICellData,
  type Worksheet,
} from '@univerjs/core'
import { ISheetClipboardService } from '@univerjs/preset-sheets-core'
import { IClipboardInterfaceService } from '@univerjs/ui'

import type { UniverRuntime } from './univer-state'

type ClipboardCell = ICellData & { displayV?: string }

/// One TSV field: booleans as TRUE/FALSE, newlines normalized to \n, and
/// CSV-style quoting when the text carries tabs/newlines/quotes.
export function clipboardField(cell: ClipboardCell | null | undefined): string {
  if (!cell) return ''
  if (
    cell.t === CellValueType.BOOLEAN &&
    (cell.v === null || cell.v === undefined || cell.v === '')
  ) {
    return ''
  }
  const text =
    cell.t === CellValueType.BOOLEAN
      ? Number(cell.v) === 0
        ? 'FALSE'
        : 'TRUE'
      : (cell.displayV ??
        // extractPureTextFromCell strips \r line breaks — keep string values
        // verbatim so embedded newlines survive to be quoted below
        (typeof cell.v === 'string' ? cell.v : extractPureTextFromCell(cell)))
  // Only normalize line endings: trailing newlines are significant cell
  // content and must survive (quoted) instead of being stripped.
  const normalized = text.replace(/\r\n|\r/g, '\n')
  return /[\t\n"]/.test(normalized) ? `"${normalized.replace(/"/g, '""')}"` : normalized
}

/// The whole plain-text clipboard slice: fields per (row, column) of the
/// copied discrete range (absolute coordinates, filtered rows already gone).
export function plainTextFromCells(
  rows: readonly number[],
  columns: readonly number[],
  cellAt: (row: number, column: number) => ClipboardCell | null | undefined,
): string {
  return rows
    .map((row) => columns.map((column) => clipboardField(cellAt(row, column))).join('\t'))
    .join('\n')
}

/// HTML fragment for a plain-text cell carrying embedded line breaks: Excel
/// reads <br> inside <td> as an in-cell newline instead of splitting rows, while
/// Univer's default extractPureTextFromCell strips \r and \n.
export function htmlClipboardCell(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/\uFEFF/g, '')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\r\n|\r|\n/g, '<br>')
}

interface CopyContent {
  plain: string
  discreteRange: { rows: number[]; cols: number[] }
}

export function installTsvClipboardFix(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instanceService = injector.get(IUniverInstanceService)
  const clipboardService = injector.get(ISheetClipboardService) as {
    generateCopyContent(
      workbookId: string,
      worksheetId: string,
      range: unknown,
      options?: { copyHookType?: string },
    ): CopyContent | null | undefined
    addClipboardHook(hook: {
      id: string
      priority?: number
      onBeforeCopy?: (unitId: string, subUnitId: string) => void
      onCopyCellContent?: (row: number, col: number) => string
      onAfterCopy?: () => void
    }): { dispose(): void }
  }
  const original = clipboardService.generateCopyContent.bind(clipboardService)
  clipboardService.generateCopyContent = (workbookId, worksheetId, range, options) => {
    const content = original(workbookId, worksheetId, range, options)
    // Special copies (formula-only) keep Univer's plain text.
    if (!content || (options?.copyHookType && options.copyHookType !== 'default-copy')) {
      return content
    }
    try {
      const worksheet = instanceService
        .getUniverSheetInstance(workbookId)
        ?.getSheetBySheetId(worksheetId)
      if (!worksheet) return content
      const { rows, cols } = content.discreteRange
      // Nothing to copy (e.g., invalid range or all rows filtered out): abort
      // so SheetClipboardService.copy() does not overwrite the clipboard.
      if (rows.length === 0 || cols.length === 0) return null
      const bounds = {
        startRow: Math.min(...rows),
        endRow: Math.max(...rows),
        startColumn: Math.min(...cols),
        endColumn: Math.max(...cols),
      }
      const matrix = worksheet.getMatrixWithMergedCells(
        bounds.startRow,
        bounds.startColumn,
        bounds.endRow,
        bounds.endColumn,
        CellModeEnum.Both,
      )
      const plain = plainTextFromCells(
        rows,
        cols,
        (row, column) => matrix.getValue(row, column) ?? null,
      )
      return { ...content, plain }
    } catch {
      return content
    }
  }

  let currentSheet: Worksheet | null = null
  const htmlHookDisposable = clipboardService.addClipboardHook({
    id: 'genoffice-html-newline-copy',
    priority: -1,
    onBeforeCopy: (unitId, subUnitId) => {
      currentSheet =
        instanceService.getUniverSheetInstance(unitId)?.getSheetBySheetId(subUnitId) ?? null
    },
    onCopyCellContent: (row, col) => {
      const cell = currentSheet?.getCell(row, col)
      if (!cell || cell.p?.body?.paragraphs || cell.p?.body?.textRuns) return ''
      if (cell.t === CellValueType.BOOLEAN || typeof cell.v !== 'string') return ''
      if (!/[\r\n]/.test(cell.v)) return ''
      return htmlClipboardCell(cell.v)
    },
    onAfterCopy: () => {
      currentSheet = null
    },
  })

  // Fallback to DOM copy event if navigator.clipboard.write is rejected (e.g.,
  // transient focus loss during Electron menu dispatch).
  const clipboardInterface = injector.get(IClipboardInterfaceService) as unknown as {
    write: (text: string, html: string, customData?: Record<string, string>) => Promise<void>
    _legacyCopyHtml?: (text: string, html: string) => void
  } | null
  const originalWrite = clipboardInterface?.write?.bind(clipboardInterface)
  if (clipboardInterface && originalWrite) {
    clipboardInterface.write = async (
      text: string,
      html: string,
      customData?: Record<string, string>,
    ) => {
      if (
        typeof navigator !== 'undefined' &&
        typeof navigator.clipboard?.write === 'function' &&
        typeof ClipboardItem !== 'undefined'
      ) {
        const baseItems: Record<string, Blob> = {
          'text/plain': new Blob([text], { type: 'text/plain' }),
          'text/html': new Blob([html], { type: 'text/html' }),
        }
        try {
          const items = customData
            ? {
                ...baseItems,
                ...Object.fromEntries(
                  Object.entries(customData).map(([type, value]) => [
                    type,
                    new Blob([value], { type }),
                  ]),
                ),
              }
            : baseItems
          await navigator.clipboard.write([new ClipboardItem(items)])
          return
        } catch {
          if (customData && Object.keys(customData).length > 0) {
            try {
              await navigator.clipboard.write([new ClipboardItem(baseItems)])
              return
            } catch {
              // Fall through to legacy DOM copy below.
            }
          }
          if (typeof clipboardInterface._legacyCopyHtml === 'function') {
            clipboardInterface._legacyCopyHtml(text, html)
            return
          }
        }
      }
      return originalWrite(text, html, customData)
    }
  }

  return {
    dispose: () => {
      clipboardService.generateCopyContent = original
      htmlHookDisposable.dispose()
      if (clipboardInterface && originalWrite) {
        clipboardInterface.write = originalWrite
      }
    },
  }
}
