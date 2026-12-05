export const AI_FONT_SIZES = ['default', 'large', 'xlarge', 'custom'] as const
export type AiPanelSide = 'left' | 'right'
export type AiFontSize = (typeof AI_FONT_SIZES)[number]

export const EDITOR_DEFAULT_FONTS = ['Times New Roman', 'Arial', 'Inter'] as const
export type EditorDefaultFont = (typeof EDITOR_DEFAULT_FONTS)[number]

export const EDITOR_DEFAULT_FONT_SIZES = [11, 12, 13, 14] as const
export type EditorDefaultFontSize = (typeof EDITOR_DEFAULT_FONT_SIZES)[number]

export const EDITOR_DEFAULT_ALIGNS = ['left', 'right', 'center', 'justify'] as const
export type EditorDefaultAlign = (typeof EDITOR_DEFAULT_ALIGNS)[number]

export const EDITOR_DEFAULT_LINE_SPACINGS = [1.15, 1.5] as const
export type EditorDefaultLineSpacing = (typeof EDITOR_DEFAULT_LINE_SPACINGS)[number]

export interface EditorDefaultPrefs {
  readonly defaultFont: EditorDefaultFont
  readonly defaultFontSize: EditorDefaultFontSize
  readonly defaultAlign: EditorDefaultAlign
  readonly defaultLineSpacing: EditorDefaultLineSpacing
}

export const DEFAULT_EDITOR_PREFS: EditorDefaultPrefs = {
  defaultFont: 'Times New Roman',
  defaultFontSize: 12,
  defaultAlign: 'left',
  defaultLineSpacing: 1.15,
}

export const EDITOR_DEFAULTS_STORAGE_KEY = 'dt_office_editor_defaults'

export function isEditorDefaultFont(value: unknown): value is EditorDefaultFont {
  return typeof value === 'string' && (EDITOR_DEFAULT_FONTS as readonly string[]).includes(value)
}

export function isEditorDefaultFontSize(value: unknown): value is EditorDefaultFontSize {
  const n = typeof value === 'string' ? Number(value) : value
  return (
    typeof n === 'number' && (EDITOR_DEFAULT_FONT_SIZES as readonly number[]).includes(n)
  )
}

export function normalizeEditorDefaultFontSize(value: unknown): EditorDefaultFontSize | null {
  const n = typeof value === 'string' ? Number(value) : value
  if (typeof n === 'number' && (EDITOR_DEFAULT_FONT_SIZES as readonly number[]).includes(n)) {
    return n as EditorDefaultFontSize
  }
  return null
}

export function isEditorDefaultAlign(value: unknown): value is EditorDefaultAlign {
  return typeof value === 'string' && (EDITOR_DEFAULT_ALIGNS as readonly string[]).includes(value)
}

export function normalizeEditorDefaultLineSpacing(
  value: unknown,
): EditorDefaultLineSpacing | null {
  const n = typeof value === 'string' ? Number(value) : value
  if (typeof n === 'number' && (EDITOR_DEFAULT_LINE_SPACINGS as readonly number[]).includes(n)) {
    return n as EditorDefaultLineSpacing
  }
  return null
}

export function readEditorDefaultsFromStorage(): Partial<EditorDefaultPrefs> {
  if (typeof localStorage === 'undefined') return {}
  try {
    const raw = localStorage.getItem(EDITOR_DEFAULTS_STORAGE_KEY)
    const parsed = raw ? (JSON.parse(raw) as Record<string, unknown>) : {}
    const font = localStorage.getItem('editor.defaultFont') ?? parsed.defaultFont
    const size = localStorage.getItem('editor.defaultFontSize') ?? parsed.defaultFontSize
    const align = localStorage.getItem('editor.defaultAlign') ?? parsed.defaultAlign
    const spacing = localStorage.getItem('editor.defaultLineSpacing') ?? parsed.defaultLineSpacing
    const result: {
      defaultFont?: EditorDefaultFont
      defaultFontSize?: EditorDefaultFontSize
      defaultAlign?: EditorDefaultAlign
      defaultLineSpacing?: EditorDefaultLineSpacing
    } = {}
    if (isEditorDefaultFont(font)) result.defaultFont = font
    const normSize = normalizeEditorDefaultFontSize(size)
    if (normSize !== null) result.defaultFontSize = normSize
    if (isEditorDefaultAlign(align)) result.defaultAlign = align
    const normSpacing = normalizeEditorDefaultLineSpacing(spacing)
    if (normSpacing !== null) result.defaultLineSpacing = normSpacing
    return result
  } catch {
    return {}
  }
}

export function writeEditorDefaultsToStorage(
  patch: Partial<EditorDefaultPrefs>,
): EditorDefaultPrefs {
  const current = {
    ...DEFAULT_EDITOR_PREFS,
    ...readEditorDefaultsFromStorage(),
  }
  const next: EditorDefaultPrefs = {
    defaultFont: isEditorDefaultFont(patch.defaultFont) ? patch.defaultFont : current.defaultFont,
    defaultFontSize:
      normalizeEditorDefaultFontSize(patch.defaultFontSize) ?? current.defaultFontSize,
    defaultAlign: isEditorDefaultAlign(patch.defaultAlign)
      ? patch.defaultAlign
      : current.defaultAlign,
    defaultLineSpacing:
      normalizeEditorDefaultLineSpacing(patch.defaultLineSpacing) ?? current.defaultLineSpacing,
  }
  if (typeof localStorage !== 'undefined') {
    try {
      localStorage.setItem(EDITOR_DEFAULTS_STORAGE_KEY, JSON.stringify(next))
      localStorage.setItem('editor.defaultFont', next.defaultFont)
      localStorage.setItem('editor.defaultFontSize', String(next.defaultFontSize))
      localStorage.setItem('editor.defaultAlign', next.defaultAlign)
      localStorage.setItem('editor.defaultLineSpacing', String(next.defaultLineSpacing))
    } catch {
      // ignore storage quota / private mode errors
    }
  }
  return next
}

export function resolveEditorDefaultPrefs(
  prefs?: Partial<AiPanelPrefs> | null,
): EditorDefaultPrefs {
  const stored = readEditorDefaultsFromStorage()
  return {
    defaultFont:
      (prefs && isEditorDefaultFont(prefs.defaultFont) ? prefs.defaultFont : undefined) ??
      stored.defaultFont ??
      DEFAULT_EDITOR_PREFS.defaultFont,
    defaultFontSize:
      (prefs ? normalizeEditorDefaultFontSize(prefs.defaultFontSize) : null) ??
      stored.defaultFontSize ??
      DEFAULT_EDITOR_PREFS.defaultFontSize,
    defaultAlign:
      (prefs && isEditorDefaultAlign(prefs.defaultAlign) ? prefs.defaultAlign : undefined) ??
      stored.defaultAlign ??
      DEFAULT_EDITOR_PREFS.defaultAlign,
    defaultLineSpacing:
      (prefs ? normalizeEditorDefaultLineSpacing(prefs.defaultLineSpacing) : null) ??
      stored.defaultLineSpacing ??
      DEFAULT_EDITOR_PREFS.defaultLineSpacing,
  }
}

/** Body text size of `.ai-chat` in every app's stylesheet; the presets scale from it */
export const AI_FONT_BASE_PX = 14
export const AI_CUSTOM_FONT_MIN_PX = 10
export const AI_CUSTOM_FONT_MAX_PX = 32

const PRESET_ZOOM: Record<Exclude<AiFontSize, 'custom'>, number> = {
  default: 1,
  large: 1.15,
  xlarge: 1.3,
}

/** AI panel display preferences, persisted by the shell in app-settings.json */
export interface AiPanelPrefs {
  readonly side: AiPanelSide
  readonly fontSize: AiFontSize
  /** Body text size in px, used only when `fontSize` is `'custom'` */
  readonly customFontSize: number
  readonly spellcheck: boolean
  /** Off: every new document opens with the panel collapsed, ignoring the remembered state */
  readonly openInNewDocs: boolean
  /** Off: the panel and its rail button are hidden and new documents never open
   * it, the way Word treats the Copilot pane — an explicit Ask-AI action (ribbon,
   * context menu, shortcut) still opens the panel for the current document, and
   * turning the switch off closes one that was already open (for users who want
   * a plain editor without a broken Ask-AI) */
  readonly showAiSidebar: boolean
  readonly defaultFont?: EditorDefaultFont
  readonly defaultFontSize?: EditorDefaultFontSize
  readonly defaultAlign?: EditorDefaultAlign
  readonly defaultLineSpacing?: EditorDefaultLineSpacing
}

export const DEFAULT_AI_PANEL_PREFS: AiPanelPrefs = {
  side: 'right',
  fontSize: 'default',
  customFontSize: AI_FONT_BASE_PX,
  spellcheck: true,
  openInNewDocs: true,
  showAiSidebar: true,
}

export function isAiFontSize(value: unknown): value is AiFontSize {
  return typeof value === 'string' && (AI_FONT_SIZES as readonly string[]).includes(value)
}

export function clampAiCustomFontSize(value: unknown): number | null {
  const n = typeof value === 'string' ? Number(value) : value
  if (typeof n !== 'number' || !Number.isFinite(n)) return null
  return Math.min(AI_CUSTOM_FONT_MAX_PX, Math.max(AI_CUSTOM_FONT_MIN_PX, Math.round(n)))
}

/** Effective body text size in px for the given preferences */
export function aiPanelFontPx(prefs: AiPanelPrefs): number {
  return prefs.fontSize === 'custom'
    ? prefs.customFontSize
    : Math.round(AI_FONT_BASE_PX * PRESET_ZOOM[prefs.fontSize])
}

/** Block zoom applied to the chat log and composer (see ai-panel-prefs.css) */
export function aiPanelZoom(prefs: AiPanelPrefs): number {
  return prefs.fontSize === 'custom'
    ? prefs.customFontSize / AI_FONT_BASE_PX
    : PRESET_ZOOM[prefs.fontSize]
}

export function sameAiPanelPrefs(a: AiPanelPrefs, b: AiPanelPrefs): boolean {
  return (
    a.side === b.side &&
    a.fontSize === b.fontSize &&
    a.customFontSize === b.customFontSize &&
    a.spellcheck === b.spellcheck &&
    a.openInNewDocs === b.openInNewDocs &&
    a.showAiSidebar === b.showAiSidebar &&
    a.defaultFont === b.defaultFont &&
    a.defaultFontSize === b.defaultFontSize &&
    a.defaultAlign === b.defaultAlign &&
    a.defaultLineSpacing === b.defaultLineSpacing
  )
}

/** Fills in defaults for missing or malformed fields (settings file, IPC payloads) */
export function normalizeAiPanelPrefs(raw: unknown): AiPanelPrefs {
  const obj = raw !== null && typeof raw === 'object' ? (raw as Record<string, unknown>) : {}
  const base: AiPanelPrefs = {
    side: obj.side === 'left' ? 'left' : 'right',
    fontSize: isAiFontSize(obj.fontSize) ? obj.fontSize : DEFAULT_AI_PANEL_PREFS.fontSize,
    customFontSize:
      clampAiCustomFontSize(obj.customFontSize) ?? DEFAULT_AI_PANEL_PREFS.customFontSize,
    spellcheck:
      typeof obj.spellcheck === 'boolean' ? obj.spellcheck : DEFAULT_AI_PANEL_PREFS.spellcheck,
    openInNewDocs:
      typeof obj.openInNewDocs === 'boolean'
        ? obj.openInNewDocs
        : DEFAULT_AI_PANEL_PREFS.openInNewDocs,
    showAiSidebar:
      typeof obj.showAiSidebar === 'boolean'
        ? obj.showAiSidebar
        : DEFAULT_AI_PANEL_PREFS.showAiSidebar,
  }
  const extra: {
    defaultFont?: EditorDefaultFont
    defaultFontSize?: EditorDefaultFontSize
    defaultAlign?: EditorDefaultAlign
    defaultLineSpacing?: EditorDefaultLineSpacing
  } = {}
  if (isEditorDefaultFont(obj.defaultFont)) extra.defaultFont = obj.defaultFont
  const normSize = normalizeEditorDefaultFontSize(obj.defaultFontSize)
  if (normSize !== null) extra.defaultFontSize = normSize
  if (isEditorDefaultAlign(obj.defaultAlign)) extra.defaultAlign = obj.defaultAlign
  const normSpacing = normalizeEditorDefaultLineSpacing(obj.defaultLineSpacing)
  if (normSpacing !== null) extra.defaultLineSpacing = normSpacing
  return Object.keys(extra).length > 0 ? { ...base, ...extra } : base
}
