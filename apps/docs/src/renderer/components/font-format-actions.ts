import type { Editor } from '@tiptap/core'
import type { Node as PMNode } from '@tiptap/pm/model'
import { isEastAsianFontName } from '../font-list'

/** Word text highlight colors (OOXML named values). */
export const HIGHLIGHT_COLORS = [
  'yellow',
  'green',
  'cyan',
  'magenta',
  'blue',
  'red',
  'darkBlue',
  'darkCyan',
  'darkGreen',
  'darkMagenta',
  'darkRed',
  'darkYellow',
  'darkGray',
  'lightGray',
  'black',
] as const

export const DEFAULT_PEN_COLOR = 'FF0000'
export const DEFAULT_PEN_HIGHLIGHT = 'yellow'

/**
 * A+/A- clicks closer together than this coalesce into one trailing apply;
 * stays above burst-click spacing (~100-200ms) while remaining attached to the click.
 */
export const FONT_STEP_COALESCE_MS = 300

export interface FontStepState {
  pending: number | null
  applied: number | null
  timer: number | null
  anchor: number
  head: number
  doc: PMNode | null
}

export function createFontStepState(): FontStepState {
  return {
    pending: null,
    applied: null,
    timer: null,
    anchor: -1,
    head: -1,
    doc: null,
  }
}

/**
 * Build the `docTextStyle` attribute patch for picking a font family.
 * East Asian faces fill every `rFonts` slot, while Latin faces update only
 * `fontAscii` so CJK fallback fonts survive.
 */
export function fontFamilyPatch(name: string): Record<string, unknown> {
  return isEastAsianFontName(name)
    ? { font: name, fontAscii: name, eastAsiaFont: name, eaSlotEmpty: false }
    : { fontAscii: name }
}

/** Apply a partial patch to `docTextStyle` using the editor's single formatting mechanism. */
export function applyTextStylePatch(
  editor: Editor,
  patch: Record<string, unknown>,
  options?: { focus?: boolean },
): boolean {
  const chain = options?.focus === false ? editor.chain() : editor.chain().focus()
  return chain.setMark('docTextStyle', patch).run()
}

/** Toggle a character mark (`bold`, `italic`, `underline`, `strike`) on the active selection. */
export function toggleCharacterMark(
  editor: Editor,
  markName: 'bold' | 'italic' | 'underline' | 'strike',
): boolean {
  return editor.chain().focus().toggleMark(markName).run()
}

/**
 * Step font size with leading apply + trailing coalescing so burst A+/A- clicks
 * do not trigger synchronous whole-document re-pagination on every click.
 */
export function applyCoalescedFontStep({
  state,
  editor,
  currentSize,
  canEdit,
  step,
  onApplied,
}: {
  state: FontStepState
  editor: Editor
  currentSize: number
  canEdit: boolean
  step: (base: number) => number
  onApplied?: () => void
}): void {
  if (!canEdit || editor.isDestroyed || !editor.isEditable) return
  const next = step(state.pending ?? currentSize)
  state.pending = next
  if (state.timer === null) {
    state.applied = next
    applyTextStylePatch(editor, { sizeHalfPoints: Math.round(next * 2) })
    onApplied?.()
  } else {
    window.clearTimeout(state.timer)
  }
  state.anchor = editor.state.selection.anchor
  state.head = editor.state.selection.head
  state.doc = editor.state.doc
  state.timer = window.setTimeout(() => {
    state.timer = null
    const pending = state.pending
    state.pending = null
    if (pending === null || pending === state.applied || editor.isDestroyed || !editor.isEditable) {
      return
    }
    if (
      editor.state.selection.anchor !== state.anchor ||
      editor.state.selection.head !== state.head ||
      editor.state.doc !== state.doc
    ) {
      return
    }
    state.applied = pending
    // Deliberately no focus(): a deferred apply must never pull focus back.
    applyTextStylePatch(editor, { sizeHalfPoints: Math.round(pending * 2) }, { focus: false })
  }, FONT_STEP_COALESCE_MS)
}
