import {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type ChangeEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
} from 'react'
import type { Editor } from '@tiptap/core'
import { isSymbolFontFamily, useScrollWindow } from '@dtoffice/ui'
import { HIGHLIGHT_CSS } from '../editor/extensions'
import type { InkTool } from '../editor/ink'
import { setInactiveSelectionShown } from '../editor/inactive-selection'
import { fontFamiliesFor, systemFamiliesBesidesCandidates } from '../font-list'
import { fontSizeLabel, fontSizeOptions, parseFontSize, stepFontSize } from '../font-sizes'
import { useI18n } from '../i18n/locale'
import { cssFontFamily } from '../line-metrics'
import { useSystemFontFamilies } from '../system-fonts'
import {
  applyCoalescedFontStep,
  applyTextStylePatch,
  createFontStepState,
  fontFamilyPatch,
  HIGHLIGHT_COLORS,
  toggleCharacterMark,
} from './font-format-actions'
import { IconCaret, IconFontColorA, IconGrowFont, IconHighlight, IconShrinkFont } from './icons'
import {
  computeMiniToolbarPosition,
  getVisibleEditorBounds,
  measureSelectionGeometry,
  resolveMiniToolbarTarget,
} from './mini-toolbar-layout'
import { RibbonColorPalette } from './ribbon-color-palette'
import type { RibbonFormatState } from './ribbon-format-state'

export interface MiniToolbarProps {
  editor: Editor
  formatState: RibbonFormatState
  /** re-renders the memoized toolbar when only the selection changed: selecting
   *  uniformly formatted text leaves formatState untouched */
  selectionKey: string | null
  hasDoc: boolean
  zoom: number
  readMode: boolean
  inkTool: InkTool
  ctxMenuOpen?: boolean
  penColor: string | null
  onPenColorChange: (color: string | null) => void
  penHighlight: string
  onPenHighlightChange: (highlight: string) => void
}

type MiniDropdown = 'fontFamily' | 'fontSize' | 'highlight' | 'color' | null

const FALLBACK_TOOLBAR_SIZE = { width: 280, height: 70 }

function keepSelectionFocus(e: ReactMouseEvent<HTMLDivElement>): void {
  const target = e.target as HTMLElement
  if (target.closest('input, select, textarea, [contenteditable="true"], .gcp-more')) return
  if (target.closest('button')) e.preventDefault()
}

function MiniToolbarInner({
  editor,
  formatState: fs,
  hasDoc,
  zoom,
  readMode,
  inkTool,
  ctxMenuOpen = false,
  penColor,
  onPenColorChange,
  penHighlight,
  onPenHighlightChange,
}: MiniToolbarProps) {
  const { t, lang } = useI18n()
  const target = resolveMiniToolbarTarget(editor, {
    hasDoc,
    editable: fs.editable,
    readMode,
    inkTool,
    ctxMenuOpen,
  })
  const ed = target?.editor ?? null
  const targetKey = target?.key ?? null

  const [dismissedKey, setDismissedKey] = useState<string | null>(null)
  const [pointerSelecting, setPointerSelecting] = useState(false)
  const [dropdown, setDropdown] = useState<MiniDropdown>(null)
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null)
  const [fontDraft, setFontDraft] = useState<string | null>(null)
  const [fontHighlight, setFontHighlight] = useState<string | null>(null)
  const [sizeDraft, setSizeDraft] = useState<string | null>(null)

  const toolbarRef = useRef<HTMLDivElement>(null)
  const fontInputRef = useRef<HTMLInputElement>(null)
  const fontCompletionRef = useRef<[number, number] | null>(null)
  const comboPressRef = useRef(false)
  const colorDialogOpenRef = useRef(false)
  const pointerDraggingRef = useRef(false)
  const fontStepRef = useRef(createFontStepState())
  const activeEdRef = useRef<Editor | null>(null)
  activeEdRef.current = ed

  const visible = target !== null && !pointerSelecting && dismissedKey !== targetKey

  // Reset transient popover state whenever selection empties or becomes non-editable.
  useEffect(() => {
    if (target !== null) return
    setDismissedKey(null)
    setDropdown(null)
    setFontDraft(null)
    setFontHighlight(null)
    setSizeDraft(null)
    setPos(null)
    colorDialogOpenRef.current = false
    setInactiveSelectionShown(editor, false)
    if (fs.sub) setInactiveSelectionShown(fs.sub, false)
  }, [target, editor, fs.sub])

  // Clear inactive selection decoration cleanly on unmount.
  useEffect(() => {
    return () => {
      if (activeEdRef.current) setInactiveSelectionShown(activeEdRef.current, false)
    }
  }, [])

  // Suppress mid-drag flicker while selecting text with the pointer; reveal once released.
  useEffect(() => {
    const onPointerDown = (e: PointerEvent) => {
      if (e.button !== 0) return
      const targetNode = e.target
      if (!(targetNode instanceof globalThis.Node)) return
      if (toolbarRef.current?.contains(targetNode)) return
      const el = targetNode instanceof Element ? targetNode : targetNode.parentElement
      if (el?.closest('.ProseMirror')) {
        pointerDraggingRef.current = true
        setPointerSelecting(true)
      }
    }
    const finishPointerDrag = () => {
      if (!pointerDraggingRef.current) return
      pointerDraggingRef.current = false
      setDismissedKey(null)
      setPointerSelecting(false)
    }
    const onPointerUp = () => {
      finishPointerDrag()
      // Margin selection bar / double-click word extension updates selection on animation frame.
      requestAnimationFrame(() => {
        if (!pointerDraggingRef.current) setPointerSelecting(false)
      })
    }
    window.addEventListener('pointerdown', onPointerDown, true)
    window.addEventListener('pointerup', onPointerUp, true)
    window.addEventListener('pointercancel', onPointerUp, true)
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true)
      window.removeEventListener('pointerup', onPointerUp, true)
      window.removeEventListener('pointercancel', onPointerUp, true)
    }
  }, [])

  const recomputePosition = useCallback(() => {
    const currentEd = activeEdRef.current
    if (!visible || !currentEd || currentEd.isDestroyed) {
      setPos(null)
      return
    }
    const geom = measureSelectionGeometry(currentEd)
    if (!geom) {
      setPos(null)
      return
    }
    const rect = toolbarRef.current?.getBoundingClientRect()
    const toolbarSize =
      rect && rect.width > 0 && rect.height > 0
        ? { width: rect.width, height: rect.height }
        : FALLBACK_TOOLBAR_SIZE
    const scroller = document.querySelector('.editor-scroll')
    const bounds = getVisibleEditorBounds(scroller, window.innerWidth, window.innerHeight)
    const next = computeMiniToolbarPosition({
      selectionRect: geom.selectionRect,
      headRect: geom.headRect,
      toolbarSize,
      bounds,
    })
    setPos((prev) =>
      prev && next && prev.left === next.left && prev.top === next.top ? prev : next,
    )
  }, [visible])

  // Position synchronously and keep aligned across scroll, zoom, resize, and formatting reflows.
  useLayoutEffect(() => {
    if (!visible || !ed) {
      setPos(null)
      return
    }
    recomputePosition()
    let rafId = requestAnimationFrame(recomputePosition)
    const schedule = () => {
      cancelAnimationFrame(rafId)
      rafId = requestAnimationFrame(recomputePosition)
    }
    const scroller = document.querySelector('.editor-scroll')
    window.addEventListener('scroll', recomputePosition, true)
    window.addEventListener('resize', recomputePosition)
    ed.on('selectionUpdate', schedule)
    ed.on('transaction', schedule)
    const ro =
      typeof ResizeObserver !== 'undefined' ? new ResizeObserver(() => recomputePosition()) : null
    ro?.observe(ed.view.dom)
    if (scroller) ro?.observe(scroller)
    if (toolbarRef.current) ro?.observe(toolbarRef.current)
    return () => {
      cancelAnimationFrame(rafId)
      window.removeEventListener('scroll', recomputePosition, true)
      window.removeEventListener('resize', recomputePosition)
      ed.off('selectionUpdate', schedule)
      ed.off('transaction', schedule)
      ro?.disconnect()
    }
  }, [
    visible,
    ed,
    targetKey,
    zoom,
    fs.fontSizePt,
    fs.fontFamily,
    fs.bold,
    fs.doc,
    recomputePosition,
  ])

  const dismissToolbar = useCallback(
    (restoreFocus: boolean) => {
      setDropdown(null)
      setFontDraft(null)
      setFontHighlight(null)
      setSizeDraft(null)
      colorDialogOpenRef.current = false
      const currentEd = activeEdRef.current
      if (currentEd) setInactiveSelectionShown(currentEd, false)
      if (targetKey) setDismissedKey(targetKey)
      if (restoreFocus && currentEd && !currentEd.isDestroyed) {
        currentEd.view.focus()
      }
    },
    [targetKey],
  )

  // Dismiss on outside clicks, Escape, and window blur (excluding native color picker dialog).
  useEffect(() => {
    if (!visible) return
    const onPointerDown = (e: PointerEvent) => {
      const targetNode = e.target
      if (targetNode instanceof globalThis.Node && toolbarRef.current?.contains(targetNode)) {
        const panelWrap = toolbarRef.current
          .querySelector('[data-mt-panel]')
          ?.closest('.rb-split-wrap')
        if (dropdown && panelWrap && !panelWrap.contains(targetNode)) {
          setDropdown(null)
        }
        return
      }
      dismissToolbar(false)
    }
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return
      if (dropdown !== null) {
        e.preventDefault()
        e.stopPropagation()
        setDropdown(null)
        setFontDraft(null)
        setFontHighlight(null)
        setSizeDraft(null)
        return
      }
      e.preventDefault()
      e.stopPropagation()
      const hadFocus = !!(
        document.activeElement && toolbarRef.current?.contains(document.activeElement)
      )
      dismissToolbar(hadFocus)
    }
    const onBlur = () => {
      if (colorDialogOpenRef.current) return
      dismissToolbar(false)
    }
    const onWindowFocus = () => {
      window.setTimeout(() => {
        colorDialogOpenRef.current = false
      }, 150)
    }
    window.addEventListener('pointerdown', onPointerDown, true)
    window.addEventListener('keydown', onKeyDown, true)
    window.addEventListener('blur', onBlur)
    window.addEventListener('focus', onWindowFocus)
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true)
      window.removeEventListener('keydown', onKeyDown, true)
      window.removeEventListener('blur', onBlur)
      window.removeEventListener('focus', onWindowFocus)
    }
  }, [visible, dropdown, dismissToolbar])

  const fontFamilies = fontFamiliesFor(lang)
  const { families: allSystemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()
  const systemFontFamilies = systemFamiliesBesidesCandidates(fontFamilies, allSystemFontFamilies)
  const fontMenuItems: Array<{ key: string; name: string; section: 'b' | 's' }> = [
    ...fontFamilies.map((name) => ({ key: `b:${name}`, name, section: 'b' as const })),
    ...systemFontFamilies.map((name) => ({ key: `s:${name}`, name, section: 's' as const })),
  ]
  const fontMenuWindow = useScrollWindow(visible && dropdown === 'fontFamily')

  useLayoutEffect(() => {
    const range = fontCompletionRef.current
    if (range && fontInputRef.current) fontInputRef.current.setSelectionRange(range[0], range[1])
    fontCompletionRef.current = null
  })

  useEffect(() => {
    if (!fontHighlight || dropdown !== 'fontFamily' || !toolbarRef.current) return
    for (const el of toolbarRef.current.querySelectorAll<HTMLElement>('[data-font-key]')) {
      if (el.dataset.fontKey === fontHighlight) {
        el.scrollIntoView?.({ block: 'nearest' })
        break
      }
    }
  }, [fontHighlight, dropdown])

  if (!visible || !ed) return null

  const currentFont = fs.fontFamily
  const currentSize = fs.fontSizePt

  const applyStyle = (patch: Record<string, unknown>) => {
    applyTextStylePatch(ed, patch)
    setDropdown(null)
  }

  const applyFont = (name: string) => {
    applyStyle(fontFamilyPatch(name))
  }

  const openFontMenu = () => {
    if (dropdown === 'fontFamily') return
    loadSystemFonts()
    setDropdown('fontFamily')
  }

  const resetFontBox = () => {
    setFontDraft(null)
    setFontHighlight(null)
  }

  const markComboPress = () => {
    comboPressRef.current = true
    window.setTimeout(() => {
      comboPressRef.current = false
    }, 0)
  }

  const onComboBlur = (reset: () => void, menu: MiniDropdown) => {
    reset()
    if (!comboPressRef.current) setDropdown((v) => (v === menu ? null : v))
  }

  const onFontTyped = (e: ChangeEvent<HTMLInputElement>) => {
    const input = e.currentTarget
    const typed = input.value
    const native = e.nativeEvent as InputEvent
    const q = typed.trim().toLowerCase()
    const match = q ? fontMenuItems.find((it) => it.name.toLowerCase().startsWith(q)) : undefined
    if (
      match &&
      native.inputType === 'insertText' &&
      !native.isComposing &&
      match.name.length > typed.length &&
      input.selectionStart === typed.length
    ) {
      input.value = match.name
      input.setSelectionRange(typed.length, match.name.length)
      fontCompletionRef.current = [typed.length, match.name.length]
      setFontDraft(match.name)
    } else {
      setFontDraft(typed)
    }
    setFontHighlight(match?.key ?? null)
    openFontMenu()
  }

  const onFontKeyDown = (e: ReactKeyboardEvent<HTMLInputElement>) => {
    if (e.nativeEvent.isComposing) return
    if (e.key === 'Enter') {
      e.preventDefault()
      const picked =
        dropdown === 'fontFamily' && fontHighlight
          ? fontMenuItems.find((it) => it.key === fontHighlight)?.name
          : undefined
      const name = (picked ?? e.currentTarget.value).trim()
      resetFontBox()
      if (name && name !== currentFont) {
        applyFont(name)
      } else {
        setDropdown(null)
        ed.chain().focus().run()
      }
    } else if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      resetFontBox()
      if (dropdown === 'fontFamily') {
        setDropdown(null)
      } else {
        dismissToolbar(true)
      }
    } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault()
      if (fontMenuItems.length === 0) return
      openFontMenu()
      const at = fontMenuItems.findIndex((it) => it.key === fontHighlight)
      const base = at === -1 ? fontMenuItems.findIndex((it) => it.name === currentFont) : at
      const next =
        e.key === 'ArrowDown' ? Math.min(base + 1, fontMenuItems.length - 1) : Math.max(base - 1, 0)
      setFontHighlight(fontMenuItems[next].key)
      setFontDraft(fontMenuItems[next].name)
    }
  }

  const commitSize = (text: string) => {
    const pt = parseFontSize(text, lang)
    setSizeDraft(null)
    if (pt !== null) {
      applyStyle({ sizeHalfPoints: Math.round(pt * 2) })
    } else {
      setDropdown(null)
      ed.chain().focus().run()
    }
  }

  const handleStepFontSize = (dir: 1 | -1) => {
    setDropdown(null)
    applyCoalescedFontStep({
      state: fontStepRef.current,
      editor: ed,
      currentSize,
      canEdit: true,
      step: (base) => stepFontSize(base, dir, lang),
    })
  }

  const toggleDropdown = (name: Exclude<MiniDropdown, null>) => {
    if (name === 'fontFamily' && dropdown !== 'fontFamily') loadSystemFonts()
    setDropdown((v) => (v === name ? null : name))
  }

  return (
    <div
      ref={toolbarRef}
      className="mini-toolbar"
      role="toolbar"
      aria-label={t('ribbonFontFamilyTip')}
      style={
        pos
          ? { left: pos.left, top: pos.top }
          : { left: 0, top: 0, visibility: 'hidden', pointerEvents: 'none' }
      }
      onMouseDown={keepSelectionFocus}
      onFocusCapture={() => {
        setInactiveSelectionShown(ed, true)
      }}
      onBlurCapture={(e) => {
        const next = e.relatedTarget as globalThis.Node | null
        if (!next || !toolbarRef.current?.contains(next)) {
          setInactiveSelectionShown(ed, false)
        }
      }}
    >
      <div className="mini-toolbar-row">
        <div className="rb-split-wrap" onPointerDown={markComboPress}>
          <input
            ref={fontInputRef}
            className="rb-select rb-font-family mt-font-family"
            value={fontDraft ?? currentFont}
            aria-label={t('ribbonFontFamilyTip')}
            data-tip={t('ribbonFontFamilyTip')}
            aria-autocomplete="both"
            onChange={onFontTyped}
            onKeyDown={onFontKeyDown}
            onFocus={(e) => {
              e.currentTarget.select()
              setInactiveSelectionShown(ed, true)
            }}
            onBlur={() => onComboBlur(resetFontBox, 'fontFamily')}
          />
          <button
            type="button"
            className="rb-caret rb-combo-caret"
            data-tip={t('ribbonFontFamilyTip')}
            aria-label={t('ribbonFontFamilyTip')}
            onClick={() => toggleDropdown('fontFamily')}
          >
            <IconCaret />
          </button>
          {dropdown === 'fontFamily' && (
            <div
              data-mt-panel=""
              className="spacing-menu rb-font-family-menu"
              ref={fontMenuWindow.ref}
              onScroll={fontMenuWindow.onScroll}
            >
              {(['b', 's'] as const).map((section) => {
                const items = fontMenuItems.filter((it) => it.section === section)
                if (items.length === 0) return null
                const offset = section === 'b' ? 0 : fontFamilies.length
                return (
                  <div key={section}>
                    <div className="rb-menu-group-label">
                      {t(section === 'b' ? 'ribbonFontsCommon' : 'ribbonFontsSystem')}
                    </div>
                    {items.map((it, i) => (
                      <button
                        key={it.key}
                        type="button"
                        data-font-key={it.key}
                        className={`${it.name === currentFont ? 'active' : ''}${
                          it.key === fontHighlight ? ' kbd-focus' : ''
                        }`}
                        style={{
                          fontFamily:
                            isSymbolFontFamily(it.name) || !fontMenuWindow.inWindow(offset + i)
                              ? undefined
                              : cssFontFamily(it.name),
                        }}
                        onClick={() => applyFont(it.name)}
                      >
                        {it.name}
                      </button>
                    ))}
                  </div>
                )
              })}
            </div>
          )}
        </div>

        <div className="rb-split-wrap" onPointerDown={markComboPress}>
          <input
            className="rb-select rb-font-size mt-font-size"
            type="text"
            inputMode="decimal"
            value={sizeDraft ?? (fs.fontSizeMixed ? '' : fontSizeLabel(currentSize, lang))}
            aria-label={t('ribbonFontSizeTip')}
            data-tip={t('ribbonFontSizeTip')}
            onChange={(e) => setSizeDraft(e.currentTarget.value)}
            onKeyDown={(e) => {
              if (e.nativeEvent.isComposing) return
              if (e.key === 'Enter') {
                e.preventDefault()
                commitSize(e.currentTarget.value)
              } else if (e.key === 'Escape') {
                e.preventDefault()
                e.stopPropagation()
                setSizeDraft(null)
                if (dropdown === 'fontSize') {
                  setDropdown(null)
                } else {
                  dismissToolbar(true)
                }
              }
            }}
            onFocus={(e) => {
              e.currentTarget.select()
              setInactiveSelectionShown(ed, true)
            }}
            onBlur={() => onComboBlur(() => setSizeDraft(null), 'fontSize')}
          />
          <button
            type="button"
            className="rb-caret rb-combo-caret"
            data-tip={t('ribbonFontSizeTip')}
            aria-label={t('ribbonFontSizeTip')}
            onClick={() => toggleDropdown('fontSize')}
          >
            <IconCaret />
          </button>
          {dropdown === 'fontSize' && (
            <div data-mt-panel="" className="spacing-menu rb-font-size-menu">
              {fontSizeOptions(lang).map((o) => (
                <button
                  key={o.name}
                  type="button"
                  className={
                    !fs.fontSizeMixed && Math.round(o.pt * 2) === Math.round(currentSize * 2)
                      ? 'active'
                      : ''
                  }
                  onClick={() => applyStyle({ sizeHalfPoints: Math.round(o.pt * 2) })}
                >
                  {o.name}
                </button>
              ))}
            </div>
          )}
        </div>

        <button
          type="button"
          className="rb-icon"
          data-tip={t('ribbonGrowFont')}
          aria-label={t('ribbonGrowFont')}
          onClick={() => handleStepFontSize(1)}
        >
          <IconGrowFont />
        </button>
        <button
          type="button"
          className="rb-icon"
          data-tip={t('ribbonShrinkFont')}
          aria-label={t('ribbonShrinkFont')}
          onClick={() => handleStepFontSize(-1)}
        >
          <IconShrinkFont />
        </button>
      </div>

      <div className="mini-toolbar-row">
        <button
          type="button"
          className={`rb-icon ${fs.bold ? 'active' : ''}`}
          aria-pressed={fs.bold}
          data-tip={t('ribbonBoldTip')}
          aria-label={t('ribbonBoldTip')}
          onClick={() => {
            setDropdown(null)
            toggleCharacterMark(ed, 'bold')
          }}
        >
          <b>B</b>
        </button>
        <button
          type="button"
          className={`rb-icon ${fs.italic ? 'active' : ''}`}
          aria-pressed={fs.italic}
          data-tip={t('ribbonItalicTip')}
          aria-label={t('ribbonItalicTip')}
          onClick={() => {
            setDropdown(null)
            toggleCharacterMark(ed, 'italic')
          }}
        >
          <i>I</i>
        </button>
        <button
          type="button"
          className={`rb-icon ${fs.underline ? 'active' : ''}`}
          aria-pressed={fs.underline}
          data-tip={t('ribbonUnderlineTip')}
          aria-label={t('ribbonUnderlineTip')}
          onClick={() => {
            setDropdown(null)
            toggleCharacterMark(ed, 'underline')
          }}
        >
          <u>U</u>
        </button>

        <span className="rb-mini-sep" />

        <div className="rb-split-wrap">
          <button
            type="button"
            className={`rb-icon rb-color-btn ${fs.highlight ? 'active' : ''}`}
            aria-pressed={!!fs.highlight}
            data-tip={t('ribbonTextHighlightColor')}
            aria-label={t('ribbonTextHighlightColor')}
            onClick={() =>
              applyStyle({
                highlight: fs.highlight === penHighlight ? null : penHighlight,
              })
            }
          >
            <span className="rb-color-glyph rb-color-glyph-svg">
              <IconHighlight />
              <span className="rb-color-bar" style={{ background: HIGHLIGHT_CSS[penHighlight] }} />
            </span>
          </button>
          <button
            type="button"
            className={`rb-caret rb-color-caret${dropdown === 'highlight' ? ' active' : ''}`}
            data-tip={t('ribbonHighlightColors')}
            aria-label={t('ribbonHighlightColors')}
            onClick={() => toggleDropdown('highlight')}
          >
            <IconCaret />
          </button>
          {dropdown === 'highlight' && (
            <div
              data-mt-panel=""
              className="color-palette color-palette-highlight color-palette-highlight-word"
            >
              <div className="color-section-title color-highlight-title">
                {t('ribbonHighlightColors')}
              </div>
              <div className="color-highlight-grid">
                {HIGHLIGHT_COLORS.map((h) => (
                  <button
                    key={h}
                    type="button"
                    className={`color-swatch color-highlight-swatch ${fs.highlight === h ? 'selected' : ''}`}
                    data-tip={h}
                    aria-label={h}
                    style={{ background: HIGHLIGHT_CSS[h] }}
                    onClick={() => {
                      onPenHighlightChange(h)
                      applyStyle({ highlight: h })
                    }}
                  />
                ))}
              </div>
              <button
                type="button"
                className={`color-none color-highlight-none ${!fs.highlight ? 'selected' : ''}`}
                onClick={() => applyStyle({ highlight: null })}
              >
                {t('ribbonNoColor')}
              </button>
            </div>
          )}
        </div>

        <div className="rb-split-wrap">
          <button
            type="button"
            className="rb-icon rb-color-btn"
            data-tip={t('ribbonFontColor')}
            aria-label={t('ribbonFontColor')}
            onClick={() => applyStyle({ color: penColor })}
          >
            <span className="rb-color-glyph rb-color-glyph-svg">
              <IconFontColorA />
              <span className="rb-color-bar" style={{ background: `#${penColor ?? '000000'}` }} />
            </span>
          </button>
          <button
            type="button"
            className={`rb-caret rb-color-caret${dropdown === 'color' ? ' active' : ''}`}
            data-tip={t('ribbonFontColor')}
            aria-label={t('ribbonFontColor')}
            onClick={() => toggleDropdown('color')}
          >
            <IconCaret />
          </button>
          {dropdown === 'color' && (
            <div data-mt-panel="" style={{ display: 'contents' }}>
              <RibbonColorPalette
                current={fs.textColor}
                noneLabel={t('ribbonAutomatic')}
                moreInputProps={{
                  onPointerDown: () => {
                    colorDialogOpenRef.current = true
                  },
                  onBlur: () => {
                    window.setTimeout(() => {
                      colorDialogOpenRef.current = false
                    }, 150)
                  },
                }}
                onPick={(hex) => {
                  colorDialogOpenRef.current = false
                  if (!hex) {
                    onPenColorChange(null)
                    applyStyle({ color: null })
                  } else {
                    onPenColorChange(hex)
                    applyStyle({ color: hex })
                  }
                }}
              />
            </div>
          )}
        </div>
      </div>
    </div>
  )
}

export const MiniToolbar = memo(MiniToolbarInner)
