import type { Editor } from '@tiptap/core'

type ViewMap = Record<string, unknown> | undefined

function sameNames(held: ViewMap, next: ViewMap): boolean {
  const a = Object.keys(held ?? {})
  const b = Object.keys(next ?? {})
  return a.length === b.length && a.every((k) => b.includes(k))
}

/**
 * Tiptap's EditorContent hands the view its node views again when it mounts.
 * The extension manager builds fresh closures on every read, so ProseMirror
 * sees "changed" node views and redraws the whole document that setContent
 * built a moment before (over a second for a long document in WebKit). With
 * the same extensions the views are the same, so the ones the view already
 * holds are kept. A view without them (EditorContent unmount clears them)
 * still gets them.
 */
export function keepNodeViewsOnMount(editor: Editor): void {
  const marked = editor as Editor & { keepsNodeViews?: boolean }
  if (marked.keepsNodeViews) return
  marked.keepsNodeViews = true
  const create = editor.createNodeViews.bind(editor)
  editor.createNodeViews = () => {
    if (editor.isDestroyed) return
    const props = editor.view.props as { nodeViews?: ViewMap; markViews?: ViewMap }
    const manager = editor.extensionManager as unknown as { nodeViews: ViewMap; markViews?: ViewMap }
    const held = props.nodeViews ?? {}
    if (
      Object.keys(held).length > 0 &&
      sameNames(held, manager.nodeViews) &&
      sameNames(props.markViews, manager.markViews)
    )
      return
    create()
  }
}
