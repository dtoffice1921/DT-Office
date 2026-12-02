/**
 * Unified spreadsheet copy flow.
 *
 * Centralizes keyboard shortcuts (Cmd+C on macOS, Ctrl+C on Windows/Linux),
 * the Edit -> Copy application menu item, and the Ribbon Copy button onto a
 * single execution path so:
 * - moving focus between the grid and the toolbar never blocks copying or
 *   drops the selection;
 * - native text inputs, non-grid DOM text selections, and in-cell / formula-bar
 *   text editing keep their own copy behavior;
 * - missing or invalid selections never clear the current clipboard; and
 * - duplicate listeners cannot fire twice for the same user action.
 */
import {
  EDITOR_ACTIVATED,
  FOCUSING_FX_BAR_EDITOR,
  IContextService,
  IUniverInstanceService,
  type IRange,
} from '@univerjs/core'
import { DocSelectionManagerService } from '@univerjs/docs'
import { SheetsSelectionsService } from '@univerjs/sheets'

import { isFormulaBarKeyTarget, isGridKeyTarget } from './clear-selection-keyboard'
import { isModalOpen } from './global-shortcuts'
import type { UniverRuntime } from './univer-state'

export interface CopyKeyEvent {
  readonly code?: string
  readonly key: string
  readonly metaKey: boolean
  readonly ctrlKey: boolean
  readonly altKey: boolean
  readonly shiftKey: boolean
  readonly defaultPrevented: boolean
  readonly isComposing: boolean
  readonly repeat?: boolean
  readonly target: EventTarget | null
}

export interface CopyKeyGuards {
  readonly isMac: boolean
  readonly modalOpen: boolean
  readonly isCellEditing: boolean
  readonly hasDomSelection?: boolean
}

const NATIVE_EDITABLE_SELECTOR = [
  'input',
  'textarea',
  'select',
  '[data-u-comp="input"]',
  '[data-u-comp="textarea"]',
  '[data-u-comp="slide-tab-item"]',
  '.shape-editable',
  '.chart-editor',
].join(', ')

/** Whether `event` is the platform's Copy chord (Cmd+C on macOS, Ctrl+C elsewhere). */
export function isCopyShortcutEvent(
  event: Pick<CopyKeyEvent, 'code' | 'key' | 'metaKey' | 'ctrlKey' | 'altKey' | 'shiftKey'>,
  isMac: boolean,
): boolean {
  if (event.altKey || event.shiftKey) return false
  const matchesKey = event.code === 'KeyC' || (!event.code && event.key.toLowerCase() === 'c')
  if (!matchesKey) return false
  return isMac ? event.metaKey && !event.ctrlKey : event.ctrlKey && !event.metaKey
}

function closestElement(node: unknown): Element | null {
  if (!node || typeof node !== 'object') return null
  if (typeof (node as Element).closest === 'function') return node as Element
  const parent = (node as { parentElement?: Element | null }).parentElement
  return parent && typeof parent.closest === 'function' ? parent : null
}

/**
 * Whether there is a non-empty DOM text selection outside Univer's hidden grid
 * focus host (for example, selected text inside the AI chat panel or a dialog).
 */
export function hasNonGridDomTextSelection(
  win: Pick<Window, 'getSelection'> | null = typeof window !== 'undefined' ? window : null,
): boolean {
  const selection = win?.getSelection?.()
  if (!selection || selection.isCollapsed || selection.toString().length === 0) return false
  const anchorEl = closestElement(selection.anchorNode)
  if (anchorEl?.closest('#univer-container [data-u-comp="editor"]')) return false
  return true
}

/**
 * Whether `target` is a native DOM input or non-grid contenteditable field
 * whose copy must go through the browser's native text selection clipboard.
 */
export function isNativeTextField(target: unknown): boolean {
  const el = closestElement(target)
  if (!el) return false
  if (el.closest(NATIVE_EDITABLE_SELECTOR)) return true
  if (el.closest('[contenteditable="true"]') && !el.closest('#univer-container')) return true
  if (el.closest('[role="dialog"], .dialog-backdrop') && el.closest('[contenteditable="true"]')) {
    return true
  }
  return false
}

/**
 * Whether the capture-phase window keydown listener should intercept `event`
 * and run the unified spreadsheet copy flow. Leaves in-cell editing, formula
 * bar editing, native text fields, modals, and DOM text selections untouched.
 */
export function shouldInterceptGridCopyKey(event: CopyKeyEvent, guards: CopyKeyGuards): boolean {
  if (!isCopyShortcutEvent(event, guards.isMac)) return false
  if (event.defaultPrevented || event.isComposing || event.repeat) return false
  if (guards.modalOpen || guards.isCellEditing) return false
  if (guards.hasDomSelection ?? hasNonGridDomTextSelection()) return false
  return isGridKeyTarget(event.target as Parameters<typeof isGridKeyTarget>[0])
}

export interface ValidSheetSelection {
  readonly workbookId: string
  readonly sheetId: string
  readonly range: IRange
}

function isValidSelectionRange(range: IRange, maxRows: number, maxColumns: number): boolean {
  return (
    Number.isInteger(range.startRow) &&
    Number.isInteger(range.startColumn) &&
    Number.isInteger(range.endRow) &&
    Number.isInteger(range.endColumn) &&
    range.startRow >= 0 &&
    range.startColumn >= 0 &&
    range.endRow >= range.startRow &&
    range.endColumn >= range.startColumn &&
    range.startRow < maxRows &&
    range.startColumn < maxColumns
  )
}

/**
 * Reads the latest active workbook, worksheet, and live selection range from
 * Univer. Returns null when there is no valid cell range to copy.
 */
export function resolveValidSheetSelection(runtime: UniverRuntime): ValidSheetSelection | null {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!workbook || !worksheet) return null
  let range: IRange | undefined
  try {
    const injector = runtime.univer.__getInjector()
    range = injector.get(SheetsSelectionsService)?.getCurrentLastSelection()?.range
  } catch {
    range = undefined
  }
  if (!range) {
    try {
      range = workbook.getActiveRange()?.getRange()
    } catch {
      range = undefined
    }
  }
  if (!range) return null
  if (!isValidSelectionRange(range, worksheet.getMaxRows(), worksheet.getMaxColumns())) {
    return null
  }
  return {
    workbookId: workbook.getId(),
    sheetId: worksheet.getSheetId(),
    range,
  }
}

export interface UnifiedCopyOptions {
  readonly isCellEditing: () => boolean
  readonly modalOpen?: () => boolean
  readonly activeElement?: Element | null
  readonly hasDomSelection?: () => boolean
  readonly execNativeCopy?: () => boolean
}

function safeInjectorGet<T>(runtime: UniverRuntime, token: unknown): T | null {
  try {
    return runtime.univer.__getInjector().get(token as never) as T
  } catch {
    return null
  }
}

/**
 * Executes Copy from any trigger (keyboard shortcut, Electron menu, or Ribbon
 * button) using the latest live state without altering cell data or selection.
 */
export async function executeUnifiedCopy(
  runtime: UniverRuntime | null | undefined,
  options: UnifiedCopyOptions,
): Promise<boolean> {
  const active =
    options.activeElement !== undefined
      ? options.activeElement
      : typeof document !== 'undefined'
        ? document.activeElement
        : null
  const hasDomSelection = options.hasDomSelection ?? hasNonGridDomTextSelection

  if (isNativeTextField(active) || hasDomSelection()) {
    const runNative =
      options.execNativeCopy ??
      (() => (typeof document !== 'undefined' ? document.execCommand('copy') : false))
    return runNative()
  }

  if (!runtime) return false

  const contextService = safeInjectorGet<{
    getContextValue(key: string): unknown
  }>(runtime, IContextService)
  const inUniverDocEditor =
    options.isCellEditing() ||
    Boolean(contextService?.getContextValue(EDITOR_ACTIVATED)) ||
    Boolean(contextService?.getContextValue(FOCUSING_FX_BAR_EDITOR)) ||
    isFormulaBarKeyTarget(active)

  if (inUniverDocEditor) {
    const docSelectionService = safeInjectorGet<{
      getDocRanges?: () => Array<{
        collapsed?: boolean
        startOffset?: number | null
        endOffset?: number | null
      }>
    }>(runtime, DocSelectionManagerService)
    const ranges = docSelectionService?.getDocRanges?.()
    if (
      ranges &&
      !ranges.some(
        (range) => !range.collapsed && range.startOffset != null && range.endOffset != null,
      )
    ) {
      // Cursor is collapsed inside the cell/formula editor: do not fall through
      // to SheetCopyCommand and overwrite the clipboard with the cell behind it.
      return false
    }
    return Boolean(await runtime.univerAPI.executeCommand('univer.command.copy'))
  }

  if ((options.modalOpen ?? isModalOpen)()) return false

  const selection = resolveValidSheetSelection(runtime)
  if (!selection) return false

  // Toolbar focus or a prior unit switch can leave Univer's focused unit unset
  // or pointing away from the workbook; restore the unit focus in Univer's
  // model (without stealing DOM focus or touching selection) so SheetCopyCommand's
  // whenSheetFocused precondition always passes.
  const instanceService = safeInjectorGet<{
    getFocusedUnit(): { getUnitId(): string } | null
    focusUnit(unitId: string): void
  }>(runtime, IUniverInstanceService)
  if (instanceService && instanceService.getFocusedUnit()?.getUnitId() !== selection.workbookId) {
    instanceService.focusUnit(selection.workbookId)
  }

  return Boolean(await runtime.univerAPI.executeCommand('univer.command.copy'))
}
