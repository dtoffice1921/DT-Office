import { useLayoutEffect, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { useI18n } from '../i18n/locale'
import { IconRefresh } from './icons'

export interface TocActionBarProps {
  editor: Editor
  visible: boolean
  needsUpdate: boolean
  onUpdateToc: () => void
}

export function TocActionBar({ editor, visible, needsUpdate, onUpdateToc }: TocActionBarProps) {
  const { t } = useI18n()
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null)

  useLayoutEffect(() => {
    if (!visible || editor.isDestroyed) {
      setPos(null)
      return
    }
    const compute = () => {
      const sel = editor.state.selection
      const dom = editor.view.nodeDOM(sel.from)
      const domEl = dom instanceof HTMLElement ? dom : null
      const matched = domEl?.classList.contains('doc-toc-line')
        ? domEl
        : (domEl?.querySelector<HTMLElement>('.doc-toc-line') ?? null)
      const el = matched ?? editor.view.dom.querySelector<HTMLElement>('.doc-toc-line') ?? domEl
      if (!el) {
        setPos(null)
        return
      }
      const rect = el.getBoundingClientRect()
      if (rect.width === 0 && rect.height === 0) {
        setPos(null)
        return
      }
      const left = Math.max(12, Math.min(rect.left, window.innerWidth - 260))
      const top = rect.top > 56 ? rect.top - 40 : Math.min(window.innerHeight - 44, rect.bottom + 8)
      setPos({ left, top })
    }
    compute()
    window.addEventListener('scroll', compute, true)
    window.addEventListener('resize', compute)
    return () => {
      window.removeEventListener('scroll', compute, true)
      window.removeEventListener('resize', compute)
    }
  }, [editor, visible, editor.state.selection.from, editor.state.selection.to, needsUpdate])

  if (!visible || !pos) return null

  return (
    <div
      className="toc-action-bar"
      style={{ left: pos.left, top: pos.top }}
      onMouseDown={(e) => e.preventDefault()}
    >
      {needsUpdate && <span className="toc-action-bar-badge">{t('ribbonTocNeedsUpdate')}</span>}
      <button
        type="button"
        className={`toc-action-bar-btn${needsUpdate ? ' stale' : ''}`}
        onClick={onUpdateToc}
      >
        <IconRefresh size={13} />
        <span>{t('ribbonTocUpdateButton')}</span>
      </button>
    </div>
  )
}
