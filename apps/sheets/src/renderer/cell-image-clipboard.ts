/**
 * Copy/Cut/Paste support for in-cell images (`cellImages` from file and
 * session `cellImageAdds`). Univer's own clipboard only sees cell values and
 * styles, so in-cell pictures ride alongside it in a cross-tab clipboard slot.
 */
import {
  cellImageAddAt,
  journalSize,
  recordCellImageAdd,
  removeCellImageAdd,
} from './edit-journal'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'
import { loadWorkbookMediaCached, rasterizeDataUrlToPng } from './workbook-media'

const CELL_IMAGE_CLIPBOARD_KEY = 'genoffice:sheets:cell-image-clipboard'

export interface CopiedCellImageItem {
  readonly rowOffset: number
  readonly colOffset: number
  readonly mediaType: 'image/png' | 'image/jpeg' | 'image/gif'
  readonly dataUrl: string
}

export interface CopiedCellImageBlock {
  readonly sourceSessionId: string
  readonly sourceSheetId: string
  readonly startRow: number
  readonly startColumn: number
  readonly endRow: number
  readonly endColumn: number
  readonly cut: boolean
  readonly copiedAt: number
  readonly items: readonly CopiedCellImageItem[]
}

let memoryClipboard: CopiedCellImageBlock | null = null

function writeCellImageClipboard(block: CopiedCellImageBlock | null): void {
  memoryClipboard = block
  if (typeof window === 'undefined') return
  try {
    if (block === null) window.localStorage.removeItem(CELL_IMAGE_CLIPBOARD_KEY)
    else window.localStorage.setItem(CELL_IMAGE_CLIPBOARD_KEY, JSON.stringify(block))
  } catch {
    /* quota exceeded: keep in-memory copy for this tab */
  }
}

function readCellImageClipboard(): CopiedCellImageBlock | null {
  if (typeof window !== 'undefined') {
    try {
      const raw = window.localStorage.getItem(CELL_IMAGE_CLIPBOARD_KEY)
      if (raw) return JSON.parse(raw) as CopiedCellImageBlock
    } catch {
      /* ignore malformed storage */
    }
  }
  return memoryClipboard
}

function nativeImageMime(dataUrl: string): 'image/png' | 'image/jpeg' | 'image/gif' | null {
  const mime = /^data:([^;,]+)[;,]/i.exec(dataUrl)?.[1]?.toLowerCase()
  return (['image/png', 'image/jpeg', 'image/gif'] as const).find((t) => t === mime) ?? null
}

/** Snapshot all in-cell images inside the active selection when Copy or Cut runs. */
export async function captureCopiedCellImages(
  runtime: UniverRuntime | null | undefined,
  state: LazyWorkbookState | null | undefined,
  cut: boolean,
): Promise<void> {
  if (!runtime || !state) {
    writeCellImageClipboard(null)
    return
  }
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const range = workbook?.getActiveRange()?.getRange()
  if (!worksheet || !range) {
    writeCellImageClipboard(null)
    return
  }
  const sheetId = worksheet.getSheetId()
  const fileImages = state.file.sheets.find((s) => s.id === sheetId)?.cellImages ?? []
  const items: CopiedCellImageItem[] = []
  const seen = new Set<string>()

  for (let r = range.startRow; r <= range.endRow; r += 1) {
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      const sessionAdd = cellImageAddAt(state.editJournal, sheetId, r, c)
      if (sessionAdd) {
        seen.add(`${r}:${c}`)
        items.push({
          rowOffset: r - range.startRow,
          colOffset: c - range.startColumn,
          mediaType: sessionAdd.mediaType,
          dataUrl: sessionAdd.dataUrl,
        })
      }
    }
  }

  for (const fileImg of fileImages) {
    if (
      fileImg.row < range.startRow ||
      fileImg.row > range.endRow ||
      fileImg.column < range.startColumn ||
      fileImg.column > range.endColumn
    ) {
      continue
    }
    const key = `${fileImg.row}:${fileImg.column}`
    if (seen.has(key)) continue
    // If cell content was overwritten/cleared in this session, the file image is already gone
    if (state.editJournal.cells.get(sheetId)?.get(key)?.hasValue) continue
    const rawUrl = await loadWorkbookMediaCached(state.file.sessionId, fileImg.id)
    if (!rawUrl) continue
    const normalized = (await rasterizeDataUrlToPng(rawUrl)) ?? rawUrl
    const mediaType = nativeImageMime(normalized)
    if (!mediaType) continue
    items.push({
      rowOffset: fileImg.row - range.startRow,
      colOffset: fileImg.column - range.startColumn,
      mediaType,
      dataUrl: normalized,
    })
  }

  if (items.length === 0) {
    writeCellImageClipboard(null)
    return
  }
  writeCellImageClipboard({
    sourceSessionId: state.file.sessionId,
    sourceSheetId: sheetId,
    startRow: range.startRow,
    startColumn: range.startColumn,
    endRow: range.endRow,
    endColumn: range.endColumn,
    cut,
    copiedAt: Date.now(),
    items,
  })
}

/** Apply copied/cut in-cell images onto the active destination cell/range on paste. */
export function applyPastedCellImages(
  runtime: UniverRuntime | null | undefined,
  state: LazyWorkbookState | null | undefined,
  onUpdated: (pendingCount: number) => void,
): boolean {
  if (!runtime || !state) return false
  const block = readCellImageClipboard()
  if (!block || block.items.length === 0) return false
  // Stale copies older than 30 minutes should not hijack unrelated pastes
  if (Date.now() - block.copiedAt > 30 * 60 * 1000) return false
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const dest = workbook?.getActiveRange()?.getRange()
  if (!worksheet || !dest) return false
  const destSheetId = worksheet.getSheetId()

  for (const item of block.items) {
    recordCellImageAdd(state.editJournal, {
      sheetId: destSheetId,
      row: dest.startRow + item.rowOffset,
      column: dest.startColumn + item.colOffset,
      mediaType: item.mediaType,
      dataUrl: item.dataUrl,
    })
  }
  if (block.cut && block.sourceSessionId === state.file.sessionId) {
    for (const item of block.items) {
      const sr = block.startRow + item.rowOffset
      const sc = block.startColumn + item.colOffset
      const dr = dest.startRow + item.rowOffset
      const dc = dest.startColumn + item.colOffset
      if (block.sourceSheetId === destSheetId && sr === dr && sc === dc) continue
      removeCellImageAdd(state.editJournal, block.sourceSheetId, sr, sc)
      workbook
        ?.getSheetBySheetId(block.sourceSheetId)
        ?.getRange(sr, sc)
        .clearContent()
    }
    writeCellImageClipboard({ ...block, cut: false })
  }
  onUpdated(journalSize(state.editJournal))
  return true
}
