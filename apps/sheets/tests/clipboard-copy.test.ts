import {
  EDITOR_ACTIVATED,
  FOCUSING_FX_BAR_EDITOR,
  IContextService,
  IUniverInstanceService,
} from '@univerjs/core'
import { DocSelectionManagerService } from '@univerjs/docs'
import { SheetsSelectionsService } from '@univerjs/sheets'
import { describe, expect, it, vi } from 'vitest'

import {
  executeUnifiedCopy,
  hasNonGridDomTextSelection,
  isCopyShortcutEvent,
  isNativeTextField,
  resolveValidSheetSelection,
  shouldInterceptGridCopyKey,
  type CopyKeyEvent,
} from '../src/renderer/clipboard-copy'

function makeTarget(hosts: readonly string[]): EventTarget {
  return {
    closest(selector: string) {
      return hosts.some((host) => selector === host || selector.includes(host)) ? {} : null
    },
  } as unknown as EventTarget
}

function makeKeyEvent(hosts: readonly string[], extra: Partial<CopyKeyEvent> = {}): CopyKeyEvent {
  return {
    code: 'KeyC',
    key: 'c',
    metaKey: false,
    ctrlKey: false,
    altKey: false,
    shiftKey: false,
    defaultPrevented: false,
    isComposing: false,
    repeat: false,
    target: makeTarget(hosts),
    ...extra,
  }
}

describe('isCopyShortcutEvent', () => {
  it('matches Cmd+C on macOS and Ctrl+C on other platforms', () => {
    expect(isCopyShortcutEvent(makeKeyEvent([], { metaKey: true }), true)).toBe(true)
    expect(isCopyShortcutEvent(makeKeyEvent([], { ctrlKey: true }), true)).toBe(false)
    expect(isCopyShortcutEvent(makeKeyEvent([], { ctrlKey: true }), false)).toBe(true)
    expect(isCopyShortcutEvent(makeKeyEvent([], { metaKey: true }), false)).toBe(false)
  })

  it('rejects extra modifiers or non-C keys', () => {
    expect(isCopyShortcutEvent(makeKeyEvent([], { metaKey: true, shiftKey: true }), true)).toBe(
      false,
    )
    expect(isCopyShortcutEvent(makeKeyEvent([], { metaKey: true, altKey: true }), true)).toBe(false)
    expect(
      isCopyShortcutEvent(makeKeyEvent([], { metaKey: true, code: 'KeyV', key: 'v' }), true),
    ).toBe(false)
  })
})

describe('shouldInterceptGridCopyKey', () => {
  it('intercepts Cmd+C on grid and when focus moved to a toolbar button', () => {
    const gridTarget = ['[contenteditable="true"]', '#univer-container']
    const toolbarButtonTarget: string[] = []
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent(gridTarget, { metaKey: true }), {
        isMac: true,
        modalOpen: false,
        isCellEditing: false,
        hasDomSelection: false,
      }),
    ).toBe(true)
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent(toolbarButtonTarget, { metaKey: true }), {
        isMac: true,
        modalOpen: false,
        isCellEditing: false,
        hasDomSelection: false,
      }),
    ).toBe(true)
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent(toolbarButtonTarget, { ctrlKey: true }), {
        isMac: false,
        modalOpen: false,
        isCellEditing: false,
        hasDomSelection: false,
      }),
    ).toBe(true)
  })

  it('does not block Cmd+C while editing inside a cell or formula bar', () => {
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent(['#univer-container'], { metaKey: true }), {
        isMac: true,
        modalOpen: false,
        isCellEditing: true,
        hasDomSelection: false,
      }),
    ).toBe(false)
    expect(
      shouldInterceptGridCopyKey(
        makeKeyEvent(['[data-u-comp="formula-bar"]', '#univer-container'], { metaKey: true }),
        {
          isMac: true,
          modalOpen: false,
          isCellEditing: false,
          hasDomSelection: false,
        },
      ),
    ).toBe(false)
  })

  it('does not block Cmd+C in native inputs, AI composer, dialogs, or DOM text selections', () => {
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent(['input, textarea, select'], { metaKey: true }), {
        isMac: true,
        modalOpen: false,
        isCellEditing: false,
        hasDomSelection: false,
      }),
    ).toBe(false)
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent(['[contenteditable="true"]'], { metaKey: true }), {
        isMac: true,
        modalOpen: false,
        isCellEditing: false,
        hasDomSelection: false,
      }),
    ).toBe(false)
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent([], { metaKey: true }), {
        isMac: true,
        modalOpen: true,
        isCellEditing: false,
        hasDomSelection: false,
      }),
    ).toBe(false)
    expect(
      shouldInterceptGridCopyKey(makeKeyEvent([], { metaKey: true }), {
        isMac: true,
        modalOpen: false,
        isCellEditing: false,
        hasDomSelection: true,
      }),
    ).toBe(false)
  })
})

describe('DOM text selection and native input helpers', () => {
  it('ignores selections inside Univer hidden grid focus host', () => {
    const win = {
      getSelection: () => ({
        isCollapsed: false,
        toString: () => 'x',
        anchorNode: makeTarget(['[data-u-comp="editor"]']) as unknown as Node,
      }),
    } as unknown as Window
    expect(hasNonGridDomTextSelection(win)).toBe(false)
  })

  it('detects non-grid DOM text selection', () => {
    const win = {
      getSelection: () => ({
        isCollapsed: false,
        toString: () => 'selected text',
        anchorNode: makeTarget(['.ai-message']) as unknown as Node,
      }),
    } as unknown as Window
    expect(hasNonGridDomTextSelection(win)).toBe(true)
  })

  it('distinguishes native inputs from Univer hidden editor host', () => {
    expect(isNativeTextField(makeTarget(['input']))).toBe(true)
    expect(isNativeTextField(makeTarget(['[contenteditable="true"]']))).toBe(true)
    expect(isNativeTextField(makeTarget(['[contenteditable="true"]', '#univer-container']))).toBe(
      false,
    )
    expect(
      isNativeTextField(makeTarget(['[data-u-comp="slide-tab-item"]', '#univer-container'])),
    ).toBe(true)
  })
})

describe('resolveValidSheetSelection & executeUnifiedCopy', () => {
  function makeRuntime(opts: {
    range?: { startRow: number; endRow: number; startColumn: number; endColumn: number } | null
    focusedUnitId?: string | null
    editorActivated?: boolean
    fxFocused?: boolean
    docRanges?: Array<{ collapsed: boolean; startOffset?: number; endOffset?: number }>
  }) {
    const executeCommand = vi.fn().mockResolvedValue(true)
    const focusUnit = vi.fn()
    let focusedId = opts.focusedUnitId === undefined ? 'wb-1' : opts.focusedUnitId
    const selectionsService = {
      getCurrentLastSelection: () => (opts.range ? { range: opts.range } : null),
    }
    const instanceService = {
      getFocusedUnit: () => (focusedId ? { getUnitId: () => focusedId } : null),
      focusUnit: (id: string) => {
        focusedId = id
        focusUnit(id)
      },
    }
    const contextService = {
      getContextValue: (key: string) => {
        if (key === EDITOR_ACTIVATED) return opts.editorActivated ?? false
        if (key === FOCUSING_FX_BAR_EDITOR) return opts.fxFocused ?? false
        return false
      },
    }
    const docSelectionService = {
      getDocRanges: () => opts.docRanges ?? [],
    }
    const injector = {
      get(token: unknown) {
        if (token === SheetsSelectionsService) return selectionsService
        if (token === IUniverInstanceService) return instanceService
        if (token === IContextService) return contextService
        if (token === DocSelectionManagerService) return docSelectionService
        return null
      },
    }
    const runtime = {
      univer: { __getInjector: () => injector },
      univerAPI: {
        executeCommand,
        getActiveWorkbook: () => ({
          getId: () => 'wb-1',
          getActiveSheet: () => ({
            getSheetId: () => 'sheet-1',
            getMaxRows: () => 1000,
            getMaxColumns: () => 100,
          }),
          getActiveRange: () => (opts.range ? { getRange: () => opts.range } : null),
        }),
      },
    }
    return { runtime: runtime as never, executeCommand, focusUnit }
  }

  it('returns null for missing or invalid selections without touching clipboard', async () => {
    const missing = makeRuntime({ range: null })
    expect(resolveValidSheetSelection(missing.runtime)).toBeNull()
    expect(
      await executeUnifiedCopy(missing.runtime, {
        isCellEditing: () => false,
        modalOpen: () => false,
        activeElement: null,
        hasDomSelection: () => false,
      }),
    ).toBe(false)
    expect(missing.executeCommand).not.toHaveBeenCalled()

    const outOfBounds = makeRuntime({
      range: { startRow: 1000, endRow: 1000, startColumn: 0, endColumn: 0 },
    })
    expect(resolveValidSheetSelection(outOfBounds.runtime)).toBeNull()
    expect(
      await executeUnifiedCopy(outOfBounds.runtime, {
        isCellEditing: () => false,
        modalOpen: () => false,
        activeElement: null,
        hasDomSelection: () => false,
      }),
    ).toBe(false)
    expect(outOfBounds.executeCommand).not.toHaveBeenCalled()
  })

  it('restores Univer unit focus when toolbar focus left focusedUnit null and runs copy', async () => {
    const r = makeRuntime({
      range: { startRow: 1, endRow: 3, startColumn: 0, endColumn: 2 },
      focusedUnitId: null,
    })
    const ok = await executeUnifiedCopy(r.runtime, {
      isCellEditing: () => false,
      modalOpen: () => false,
      activeElement: makeTarget(['button']) as unknown as Element,
      hasDomSelection: () => false,
    })
    expect(ok).toBe(true)
    expect(r.focusUnit).toHaveBeenCalledWith('wb-1')
    expect(r.executeCommand).toHaveBeenCalledTimes(1)
    expect(r.executeCommand).toHaveBeenCalledWith('univer.command.copy')
  })

  it('copies selected text inside cell editor and avoids overwriting clipboard when cursor is collapsed', async () => {
    const withSelection = makeRuntime({
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      editorActivated: true,
      docRanges: [{ collapsed: false, startOffset: 1, endOffset: 5 }],
    })
    expect(
      await executeUnifiedCopy(withSelection.runtime, {
        isCellEditing: () => true,
        modalOpen: () => false,
        activeElement: null,
        hasDomSelection: () => false,
      }),
    ).toBe(true)
    expect(withSelection.executeCommand).toHaveBeenCalledWith('univer.command.copy')

    const collapsed = makeRuntime({
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      editorActivated: true,
      docRanges: [{ collapsed: true, startOffset: 2, endOffset: 2 }],
    })
    expect(
      await executeUnifiedCopy(collapsed.runtime, {
        isCellEditing: () => true,
        modalOpen: () => false,
        activeElement: null,
        hasDomSelection: () => false,
      }),
    ).toBe(false)
    expect(collapsed.executeCommand).not.toHaveBeenCalled()
  })

  it('delegates native text fields to native copy without running sheet copy', async () => {
    const r = makeRuntime({
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
    })
    const execNativeCopy = vi.fn().mockReturnValue(true)
    expect(
      await executeUnifiedCopy(r.runtime, {
        isCellEditing: () => false,
        modalOpen: () => false,
        activeElement: makeTarget(['input']) as unknown as Element,
        hasDomSelection: () => false,
        execNativeCopy,
      }),
    ).toBe(true)
    expect(execNativeCopy).toHaveBeenCalledTimes(1)
    expect(r.executeCommand).not.toHaveBeenCalled()
  })
})
