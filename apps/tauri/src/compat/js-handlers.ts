/**
 * Channels answered on the JS side of the compatibility layer, because the
 * logic is already renderer-safe TypeScript elsewhere in the repo:
 * - AI panel preferences (normalization lives in @genoffice/ui);
 * - the HTML editor's preview/print documents, which need the `<base>` built
 *   by apps/html/src/main/preview-document.ts so relative assets resolve
 *   through `html-asset://`.
 */
import { DEFAULT_AI_PANEL_PREFS, normalizeAiPanelPrefs } from '@genoffice/ui/ai-panel-prefs'
import type { AiPanelPrefs } from '@genoffice/ui/ai-panel-prefs'
import { assetBaseHref, buildPreviewDocument } from '../../../html/src/main/preview-document'
import { FALL_THROUGH, type HandlerContext, type JsHandler } from './ipc-renderer'

/**
 * Phase 5 brings the AI back end to the Lite build. Before that the panel was
 * hidden by default, and preferences saved then carry that choice, so they are
 * kept under a new key and the panel starts visible again.
 */
const AI_PREFS_KEY = 'dto-tauri:ai-panel-prefs-v2'

function readAiPrefs(storage: Storage | undefined): AiPanelPrefs {
  try {
    const raw = storage?.getItem(AI_PREFS_KEY)
    return raw ? normalizeAiPanelPrefs(JSON.parse(raw)) : DEFAULT_AI_PANEL_PREFS
  } catch {
    return DEFAULT_AI_PANEL_PREFS
  }
}

export function dirnameOf(path: string): string {
  const cut = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'))
  if (cut > 0) return path.slice(0, cut)
  return cut === 0 ? path.slice(0, 1) : ''
}

/** The HTML document as the preview and print windows load it. */
export function withAssetBase(html: string, docPath: string | null): string {
  const base = docPath ? assetBaseHref(dirnameOf(docPath)) : null
  return buildPreviewDocument(html, base)
}

function rewriteHtmlRequest(context: HandlerContext, channel: string, args: unknown[]) {
  const request = args[0] as { html?: unknown } | null
  if (!request || typeof request.html !== 'string') return FALL_THROUGH
  const html = withAssetBase(request.html, context.docPath())
  return context.forwardInvoke(channel, [{ ...request, html }, ...args.slice(1)])
}

export function createJsHandlers(
  storage: Storage | undefined = globalThis.localStorage,
): Record<string, JsHandler> {
  return {
    'app:get-ai-panel-prefs': () => readAiPrefs(storage),
    'app:set-ai-panel-prefs': (context, args) => {
      const patch = args[0] && typeof args[0] === 'object' ? args[0] : {}
      const next = normalizeAiPanelPrefs({ ...readAiPrefs(storage), ...patch })
      storage?.setItem(AI_PREFS_KEY, JSON.stringify(next))
      context.emitLocal('app:ai-panel-prefs-changed', [next])
      return next
    },
    'html:preview-update': (context, args) => {
      if (typeof args[0] !== 'string') return FALL_THROUGH
      context.forwardSend('html:preview-update', [withAssetBase(args[0], context.docPath())])
      return null
    },
    'html:export-pdf': (context, args) => rewriteHtmlRequest(context, 'html:export-pdf', args),
    'html:print-html': (context, args) => rewriteHtmlRequest(context, 'html:print-html', args),
  }
}
