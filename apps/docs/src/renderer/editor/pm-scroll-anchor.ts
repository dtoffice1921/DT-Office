/**
 * ProseMirror re-anchors the scroller by hand after a view update when the
 * engine has no CSS scroll anchoring (it tests `style.overflowAnchor == null`),
 * which is WebKit's case. Plugin views that dispatch from inside an update
 * (tab stops, pagination gaps) nest those re-anchors, and with the canvas zoom
 * swapped to 1 in between they add up: the view drifts up on every save.
 * Chromium (Electron) never takes that path; this gives WebKit the same. Only
 * an engine without the property gets the marker, so native anchoring, where
 * it exists, is left alone.
 */
export function skipManualScrollAnchor(dom: HTMLElement): void {
  const style = dom.style as CSSStyleDeclaration & { overflowAnchor?: string }
  if (style.overflowAnchor == null) style.overflowAnchor = 'auto'
}
