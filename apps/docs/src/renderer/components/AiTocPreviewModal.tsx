import { useState } from 'react'
import type { TocPreviewItem, TocSequenceGap } from '../ai/ai-toc'
import { useI18n } from '../i18n/locale'
import { useModalKeys } from './modal-keys'

export interface AiTocPreviewModalProps {
  loading: boolean
  error: string | null
  items: TocPreviewItem[]
  sequenceGaps?: TocSequenceGap[]
  isUpdatingExisting: boolean
  hasExistingStyledHeadings: boolean
  onToggleItem: (id: number) => void
  onChangeLevel: (id: number, level: number) => void
  onRetryAi: () => void
  onUseExistingHeadings: () => void
  onConfirm: () => void
  onClose: () => void
}

const LEVELS = [1, 2, 3, 4, 5, 6] as const

export function AiTocPreviewModal({
  loading,
  error,
  items,
  sequenceGaps = [],
  isUpdatingExisting,
  hasExistingStyledHeadings,
  onToggleItem,
  onChangeLevel,
  onRetryAi,
  onUseExistingHeadings,
  onConfirm,
  onClose,
}: AiTocPreviewModalProps) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [showAllCandidates, setShowAllCandidates] = useState(false)

  const checkedItems = items.filter((item) => item.checked)
  const checkedCount = checkedItems.length
  const recoveredCount = checkedItems.filter((item) => item.recovered).length
  const excludedDocHeadings = items.filter(
    (item) => !item.checked && (item.existingLevel !== null || item.recovered),
  )
  const missingSequenceCount = sequenceGaps.reduce((sum, g) => sum + g.missingLabels.length, 0)
  const visibleItems =
    showAllCandidates || checkedCount === 0 ? items : checkedItems

  return (
    <div
      ref={modalKeys.ref}
      className="modal-backdrop"
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal ai-toc-modal" role="dialog" aria-modal="true" aria-labelledby="ai-toc-title">
        <h2 id="ai-toc-title">{t('ribbonAiTocPreviewTitle')}</h2>
        <p className="ai-toc-subtitle">
          {isUpdatingExisting ? t('ribbonAiTocPreviewDescUpdate') : t('ribbonAiTocPreviewDesc')}
        </p>

        {!loading && <div className="ai-toc-flat-note">{t('ribbonAiTocFlatNotice')}</div>}

        {!loading && items.length > 0 && (
          <div className="ai-toc-compare-box">
            <div>
              {recoveredCount > 0
                ? t('ribbonAiTocCompareRecovered', {
                    found: checkedCount,
                    recovered: recoveredCount,
                    missing: missingSequenceCount,
                  })
                : t('ribbonAiTocCompareFound', {
                    found: checkedCount,
                    missing: missingSequenceCount,
                  })}
            </div>
            {excludedDocHeadings.length > 0 && (
              <div className="ai-toc-compare-excluded">
                {t('ribbonAiTocCompareExcluded', {
                  count: excludedDocHeadings.length,
                  titles: excludedDocHeadings
                    .slice(0, 3)
                    .map((h) => h.text)
                    .join('; '),
                })}
              </div>
            )}
          </div>
        )}

        {loading && <div className="ai-toc-status-box">{t('ribbonAiTocAnalyzing')}</div>}

        {!loading && error && (
          <div className="ai-toc-status-box error">
            <div>{error}</div>
            <div className="modal-actions" style={{ marginTop: 8, justifyContent: 'flex-start' }}>
              <button type="button" className="btn-ghost" onClick={onRetryAi}>
                {t('ribbonAiTocRetry')}
              </button>
              {hasExistingStyledHeadings && (
                <button type="button" className="btn-ghost" onClick={onUseExistingHeadings}>
                  {t('ribbonAiTocUseExisting')}
                </button>
              )}
            </div>
          </div>
        )}

        {!loading && sequenceGaps.length > 0 && (
          <div className="ai-toc-gap-box" role="alert">
            <div className="ai-toc-gap-title">{t('ribbonAiTocGapWarningTitle')}</div>
            <ul className="ai-toc-gap-list">
              {sequenceGaps.map((gap) => (
                <li key={gap.id}>
                  {gap.kind === 'between' && gap.afterText
                    ? t('ribbonAiTocMissingItemBetween', {
                        missing: gap.missingLabels.join(', '),
                        after: gap.afterText,
                        before: gap.beforeText,
                      })
                    : t('ribbonAiTocMissingItemBefore', {
                        missing: gap.missingLabels.join(', '),
                        before: gap.beforeText,
                      })}
                </li>
              ))}
            </ul>
          </div>
        )}

        {!loading && items.length === 0 && !error && (
          <div className="ai-toc-status-box">{t('ribbonAiTocNoCandidates')}</div>
        )}

        {!loading && items.length > 0 && (
          <>
            <div className="ai-toc-toolbar">
              <span>{t('ribbonAiTocSelectedCount', { count: checkedCount, total: items.length })}</span>
              <button
                type="button"
                className="ai-toc-toggle-btn"
                onClick={() => setShowAllCandidates((v) => !v)}
              >
                {showAllCandidates ? t('ribbonAiTocShowSelectedOnly') : t('ribbonAiTocShowAllCandidates')}
              </button>
            </div>
            <div className="ai-toc-list">
              {visibleItems.map((item) => (
                <div
                  key={item.id}
                  className={`ai-toc-row${item.checked ? '' : ' unchecked'}`}
                >
                  <input
                    type="checkbox"
                    checked={item.checked}
                    aria-label={item.text}
                    onChange={() => onToggleItem(item.id)}
                  />
                  <span className="ai-toc-row-title" title={item.text}>
                    {item.text}
                  </span>
                  {item.recovered && (
                    <span className="ai-toc-badge-recovered">{t('ribbonAiTocRecoveredBadge')}</span>
                  )}
                  {item.pageText && (
                    <span className="ai-toc-row-page">
                      {t('ribbonAiTocPageShort', { page: item.pageText })}
                    </span>
                  )}
                  <select
                    className="ai-toc-level-select"
                    aria-label={t('ribbonAiTocLevelSelect')}
                    value={item.level}
                    disabled={!item.checked}
                    onChange={(e) => onChangeLevel(item.id, Number(e.target.value))}
                  >
                    {LEVELS.map((lvl) => (
                      <option key={lvl} value={lvl}>
                        {t('ribbonAiTocLevelN', { n: lvl })}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
            </div>
          </>
        )}

        <div className="modal-actions">
          <button type="button" className="btn-ghost" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            disabled={loading || checkedCount === 0}
            onClick={onConfirm}
          >
            {isUpdatingExisting ? t('ribbonTocUpdateButton') : t('ribbonAiTocConfirmInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}
