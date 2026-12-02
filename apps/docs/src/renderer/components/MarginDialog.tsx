import { useEffect, useRef, useState } from 'react'
import type { SectionSettings } from '@genoffice/docx-engine'
import { useI18n, type StringKey } from '../i18n/locale'
import { useModalKeys } from './modal-keys'
import { LengthInput } from './LengthInput'

export interface PageMargins {
  top: number
  right: number
  bottom: number
  left: number
}

export type MarginScope = 'section' | 'document'

export interface MarginApplyResult {
  margins: PageMargins
  mirror: boolean
  gutter: number
  headerDist: number
  footerDist: number
  orientation: SectionSettings['orientation']
  scope: MarginScope
}

/** Word rejects margins that leave less than about one inch of body */
const MIN_BODY_TWIPS = 1440
const MAX_HF_DIST_TWIPS = 31680

export const marginsFitPage = (
  margins: PageMargins,
  pageWidth: number,
  pageHeight: number,
  gutter = 0,
  gutterAtTop = false,
): boolean =>
  margins.left + margins.right + (gutterAtTop ? 0 : gutter) <= pageWidth - MIN_BODY_TWIPS &&
  margins.top + margins.bottom + (gutterAtTop ? gutter : 0) <= pageHeight - MIN_BODY_TWIPS

type Side = 'top' | 'bottom' | 'left' | 'right'

const SIDES: Array<[Side, StringKey]> = [
  ['top', 'ribbonMarginTop'],
  ['bottom', 'ribbonMarginBottom'],
  ['left', 'ribbonMarginLeft'],
  ['right', 'ribbonMarginRight'],
]

export function MarginDialog({
  margins,
  mirror: initialMirror,
  pageWidth,
  pageHeight,
  section,
  multiSection = false,
  onApply,
  onApplySection,
  onClose,
}: {
  margins: PageMargins
  /** w:mirrorMargins: left/right are inside/outside (Word's Multiple pages: Mirror margins) */
  mirror: boolean
  pageWidth: number
  pageHeight: number
  /** Current section settings; when provided, exposes full margin/gutter/header/footer/orientation/scope options */
  section?: SectionSettings
  multiSection?: boolean
  onApply?: (next: PageMargins, mirror: boolean) => void
  onApplySection?: (result: MarginApplyResult) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const initialGutter = section?.gutter ?? 0
  const gutterAtTop = !!section?.gutterAtTop
  // SectionSettings folds gutter into marginLeft (or marginTop when gutterAtTop);
  // unfold it here so the user edits the base margin and gutter separately like Word.
  const [next, setNext] = useState<PageMargins>(() =>
    section
      ? {
          top: gutterAtTop ? Math.max(0, section.marginTop - initialGutter) : section.marginTop,
          bottom: section.marginBottom,
          left: gutterAtTop ? section.marginLeft : Math.max(0, section.marginLeft - initialGutter),
          right: section.marginRight,
        }
      : margins,
  )
  const [gutter, setGutter] = useState(initialGutter)
  const [headerDist, setHeaderDist] = useState(section?.headerDist ?? 720)
  const [footerDist, setFooterDist] = useState(section?.footerDist ?? 720)
  const [orientation, setOrientation] = useState<SectionSettings['orientation']>(
    section?.orientation ?? (pageWidth > pageHeight ? 'landscape' : 'portrait'),
  )
  const [mirror, setMirror] = useState(initialMirror)
  const [scope, setScope] = useState<MarginScope>(multiSection ? 'section' : 'document')
  // Enter inside a field commits its value first; submit runs on the flushed state
  const [submitTick, setSubmitTick] = useState(0)
  const modalKeys = useModalKeys(onClose)

  const baseW = section?.pageWidth ?? pageWidth
  const baseH = section?.pageHeight ?? pageHeight
  const baseOrient = section?.orientation ?? (baseW > baseH ? 'landscape' : 'portrait')
  const orientChanged = !!section && orientation !== baseOrient
  const effW = orientChanged ? baseH : baseW
  const effH = orientChanged ? baseW : baseH
  const tooLarge = !marginsFitPage(next, effW, effH, section ? gutter : 0, gutterAtTop)

  const submit = () => {
    if (tooLarge) return
    if (section && onApplySection) {
      onApplySection({
        margins: next,
        mirror,
        gutter,
        headerDist,
        footerDist,
        orientation,
        scope,
      })
    } else {
      onApply?.(next, mirror)
    }
    onClose()
  }
  const submitRef = useRef(submit)
  submitRef.current = submit
  useEffect(() => {
    if (submitTick) submitRef.current()
  }, [submitTick])

  const sideLabel = (side: Side, labelKey: StringKey): string => {
    if (!mirror) return t(labelKey)
    return t(
      side === 'left' ? 'ribbonMarginInside' : side === 'right' ? 'ribbonMarginOutside' : labelKey,
    )
  }
  const field = ([side, labelKey]: [Side, StringKey]) => (
    <label key={side}>
      {sideLabel(side, labelKey)}
      <LengthInput
        value={next[side]}
        min={0}
        max={side === 'left' || side === 'right' ? effW : effH}
        ariaLabel={sideLabel(side, labelKey)}
        live
        onCommit={(twips) => setNext((m) => ({ ...m, [side]: twips ?? 0 }))}
        onEnter={() => setSubmitTick((n) => n + 1)}
      />
    </label>
  )

  return (
    <div
      className="modal-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal margin-dialog" role="dialog" aria-label={t('ribbonMarginDialogTitle')}>
        <h2>{t('ribbonMarginDialogTitle')}</h2>
        <div className="modal-row margin-row">{SIDES.slice(0, 2).map(field)}</div>
        <div className="modal-row margin-row">{SIDES.slice(2).map(field)}</div>
        {section && (
          <>
            <div className="modal-row margin-row">
              <label>
                {t('ribbonMarginGutter')}
                <LengthInput
                  value={gutter}
                  min={0}
                  max={gutterAtTop ? effH : effW}
                  ariaLabel={t('ribbonMarginGutter')}
                  live
                  onCommit={(twips) => setGutter(Math.max(0, twips ?? 0))}
                  onEnter={() => setSubmitTick((n) => n + 1)}
                />
              </label>
              <label>
                {t('ribbonOrientation')}
                <select
                  value={orientation}
                  aria-label={t('ribbonOrientation')}
                  onChange={(e) =>
                    setOrientation(e.target.value as SectionSettings['orientation'])
                  }
                >
                  <option value="portrait">{t('ribbonPortrait')}</option>
                  <option value="landscape">{t('ribbonLandscape')}</option>
                </select>
              </label>
            </div>
            <div className="modal-row margin-row">
              <label>
                {t('ribbonHfHeaderFromTop')}
                <LengthInput
                  value={headerDist}
                  min={0}
                  max={Math.min(MAX_HF_DIST_TWIPS, effH)}
                  ariaLabel={t('ribbonHfHeaderFromTop')}
                  live
                  onCommit={(twips) => setHeaderDist(Math.max(0, twips ?? 0))}
                  onEnter={() => setSubmitTick((n) => n + 1)}
                />
              </label>
              <label>
                {t('ribbonHfFooterFromBottom')}
                <LengthInput
                  value={footerDist}
                  min={0}
                  max={Math.min(MAX_HF_DIST_TWIPS, effH)}
                  ariaLabel={t('ribbonHfFooterFromBottom')}
                  live
                  onCommit={(twips) => setFooterDist(Math.max(0, twips ?? 0))}
                  onEnter={() => setSubmitTick((n) => n + 1)}
                />
              </label>
            </div>
          </>
        )}
        <div className="modal-row margin-row">
          <label>
            {t('ribbonMarginPages')}
            <select
              value={mirror ? 'mirror' : 'normal'}
              onChange={(e) => setMirror(e.target.value === 'mirror')}
            >
              <option value="normal">{t('ribbonMarginPagesNormal')}</option>
              <option value="mirror">{t('ribbonMarginPagesMirror')}</option>
            </select>
          </label>
          {section && (
            <label>
              {t('ribbonPaperApplyTo')}
              <select
                value={scope}
                aria-label={t('ribbonPaperApplyTo')}
                onChange={(e) => setScope(e.target.value as MarginScope)}
              >
                <option value="section">{t('ribbonPaperApplySection')}</option>
                <option value="document">{t('ribbonPaperApplyDocument')}</option>
              </select>
            </label>
          )}
        </div>
        {tooLarge && <div className="modal-error">{t('ribbonMarginTooLarge')}</div>}
        <div className="modal-actions">
          <button type="button" className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button type="button" className="btn-primary" disabled={tooLarge} onClick={submit}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
