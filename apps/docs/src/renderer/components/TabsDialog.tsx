import { useEffect, useState } from 'react'
import type { Editor } from '@tiptap/core'
import type { TabStop } from '@genoffice/docx-engine'
import { useI18n, type StringKey } from '../i18n/locale'
import { useMeasurement } from '../use-measurement'
import { setInactiveSelectionShown } from '../editor/inactive-selection'
import { useModalKeys } from './modal-keys'
import { LengthInput } from './LengthInput'
import { directTabStops, isRenderableTabStop, readParagraphTabStops } from './Ruler'

type AlignVal = Exclude<TabStop['val'], 'clear'>
type LeaderVal = NonNullable<TabStop['leader']>

const ALIGN_OPTIONS: Array<{ val: AlignVal; key: StringKey }> = [
  { val: 'left', key: 'appTabLeft' },
  { val: 'center', key: 'appTabCenter' },
  { val: 'right', key: 'appTabRight' },
  { val: 'decimal', key: 'appTabDecimal' },
  { val: 'bar', key: 'appTabBar' },
]

const LEADER_OPTIONS: Array<{ val: LeaderVal; key: StringKey }> = [
  { val: 'none', key: 'appTabsLeaderNone' },
  { val: 'dot', key: 'appTabsLeaderDot' },
  { val: 'hyphen', key: 'appTabsLeaderHyphen' },
  { val: 'underscore', key: 'appTabsLeaderUnderscore' },
]

const DEFAULT_TAB_TWIPS = 720

function buildStop(pos: number, val: AlignVal, leader: LeaderVal): TabStop {
  return leader !== 'none' ? { pos, val, leader } : { pos, val }
}

function sameStop(a: TabStop, b: TabStop): boolean {
  return a.pos === b.pos && a.val === b.val && (a.leader ?? 'none') === (b.leader ?? 'none')
}

export function TabsDialog({
  editor,
  pageWidth,
  bodyLeft,
  initialStop,
  onTabStopsChange,
  onClose,
}: {
  editor: Editor
  pageWidth: number
  bodyLeft: number
  initialStop?: TabStop | null
  onTabStopsChange: (stops: TabStop[] | null) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const measure = useMeasurement()
  const modalKeys = useModalKeys(onClose)

  // Keep the document selection visibly highlighted while the modal inputs hold focus
  useEffect(() => {
    setInactiveSelectionShown(editor, true)
    return () => setInactiveSelectionShown(editor, false)
  }, [editor])

  const [{ stops: origStops, relStops }] = useState(() => readParagraphTabStops(editor))
  const [workingStops, setWorkingStops] = useState<TabStop[]>(() =>
    origStops.filter(isRenderableTabStop).sort((a, b) => a.pos - b.pos),
  )

  const initialIdx = (() => {
    const list = origStops.filter(isRenderableTabStop).sort((a, b) => a.pos - b.pos)
    if (list.length === 0) return null
    if (initialStop) {
      const match = list.findIndex(
        (s) => s.pos === initialStop.pos && s.val === initialStop.val,
      )
      if (match >= 0) return match
    }
    return 0
  })()

  const [selectedIdx, setSelectedIdx] = useState<number | null>(initialIdx)
  const initialSelected = initialIdx !== null ? workingStops[initialIdx] : undefined
  const [posTwips, setPosTwips] = useState<number | null>(initialSelected?.pos ?? null)
  const [val, setVal] = useState<AlignVal>(
    initialSelected && initialSelected.val !== 'clear' ? initialSelected.val : 'left',
  )
  const [leader, setLeader] = useState<LeaderVal>(initialSelected?.leader ?? 'none')

  const defaultTabTwips = editor.storage?.tabStops?.defaultTabStopTwips ?? DEFAULT_TAB_TWIPS
  const minPos = -bodyLeft
  const maxPos = pageWidth - bodyLeft

  const selectRow = (idx: number | null, list = workingStops) => {
    setSelectedIdx(idx)
    const item = idx !== null ? list[idx] : undefined
    if (item) {
      setPosTwips(item.pos)
      setVal(item.val === 'clear' ? 'left' : item.val)
      setLeader(item.leader ?? 'none')
    } else {
      setPosTwips(null)
    }
  }

  const selectedStop = selectedIdx !== null ? workingStops[selectedIdx] : undefined
  const selectedDirty =
    !!selectedStop &&
    posTwips !== null &&
    !sameStop(selectedStop, buildStop(posTwips, val, leader))

  const handleSet = () => {
    if (posTwips === null || !Number.isFinite(posTwips)) return
    const nextStop = buildStop(Math.round(posTwips), val, leader)
    const filtered = workingStops.filter((s) => Math.abs(s.pos - nextStop.pos) > 1)
    const next = [...filtered, nextStop].sort((a, b) => a.pos - b.pos)
    setWorkingStops(next)
    const idx = next.findIndex((s) => s.pos === nextStop.pos && s.val === nextStop.val)
    selectRow(idx >= 0 ? idx : null, next)
  }

  const handleUpdate = () => {
    if (selectedIdx === null || posTwips === null || !Number.isFinite(posTwips)) return
    const nextStop = buildStop(Math.round(posTwips), val, leader)
    const withoutSelected = workingStops.filter(
      (s, i) => i !== selectedIdx && Math.abs(s.pos - nextStop.pos) > 1,
    )
    const next = [...withoutSelected, nextStop].sort((a, b) => a.pos - b.pos)
    setWorkingStops(next)
    const idx = next.findIndex((s) => s.pos === nextStop.pos && s.val === nextStop.val)
    selectRow(idx >= 0 ? idx : null, next)
  }

  const handleClear = () => {
    if (selectedIdx === null) return
    const next = workingStops.filter((_, i) => i !== selectedIdx)
    setWorkingStops(next)
    if (next.length === 0) selectRow(null, next)
    else selectRow(Math.min(selectedIdx, next.length - 1), next)
  }

  const handleClearAll = () => {
    setWorkingStops([])
    selectRow(null, [])
  }

  const handleOk = () => {
    let finalStops = workingStops
    if (selectedDirty && selectedIdx !== null && posTwips !== null) {
      const updated = buildStop(Math.round(posTwips), val, leader)
      finalStops = [
        ...workingStops.filter((s, i) => i !== selectedIdx && Math.abs(s.pos - updated.pos) > 1),
        updated,
      ].sort((a, b) => a.pos - b.pos)
    } else if (
      selectedIdx === null &&
      posTwips !== null &&
      !workingStops.some((s) => Math.abs(s.pos - Math.round(posTwips)) <= 1)
    ) {
      const added = buildStop(Math.round(posTwips), val, leader)
      finalStops = [...workingStops, added].sort((a, b) => a.pos - b.pos)
    }
    const direct = directTabStops(origStops, finalStops)
    const out = direct.length > 0 || relStops.length > 0 ? [...direct, ...relStops] : null
    onTabStopsChange(out)
    onClose()
  }

  const alignLabel = (v: TabStop['val']): string => {
    const found = ALIGN_OPTIONS.find((o) => o.val === v)
    return found ? t(found.key) : v
  }

  return (
    <div
      className="modal-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal tabs-dialog" role="dialog" aria-label={t('appTabsDialogTitle')}>
        <h2>{t('appTabsDialogTitle')}</h2>

        <div className="tabs-dlg-top">
          <div className="tabs-dlg-left">
            <label>
              {t('appTabsPosition')}
              <LengthInput
                value={posTwips}
                min={minPos}
                max={maxPos}
                allowEmpty
                live
                ariaLabel={t('appTabsPosition')}
                onCommit={(twips) => setPosTwips(twips)}
                onEnter={() => {
                  if (selectedDirty) handleUpdate()
                  else handleSet()
                }}
              />
            </label>
            <div className="tabs-dlg-list" role="listbox" aria-label={t('appTabsPosition')}>
              {workingStops.length === 0 ? (
                <div className="tabs-dlg-empty">{t('appTabsEmpty')}</div>
              ) : (
                workingStops.map((stop, idx) => (
                  <button
                    key={`${stop.pos}:${stop.val}:${idx}`}
                    type="button"
                    role="option"
                    aria-selected={selectedIdx === idx}
                    className={`tabs-dlg-item${selectedIdx === idx ? ' active' : ''}`}
                    onClick={() => selectRow(idx)}
                  >
                    <span className="tabs-dlg-item-pos">{measure.format(stop.pos)}</span>
                    <span className="tabs-dlg-item-meta">
                      {alignLabel(stop.val)}
                      {stop.leader && stop.leader !== 'none' ? ` · ${stop.leader}` : ''}
                    </span>
                  </button>
                ))
              )}
            </div>
          </div>

          <div className="tabs-dlg-right">
            <div className="tabs-dlg-default">
              <span>{t('appTabsDefault')}</span>
              <strong>{measure.format(defaultTabTwips)}</strong>
            </div>

            <fieldset className="tabs-dlg-group">
              <legend>{t('appTabsAlignment')}</legend>
              {ALIGN_OPTIONS.map((opt) => (
                <label key={opt.val} className="tabs-dlg-radio">
                  <input
                    type="radio"
                    name="tab-align"
                    value={opt.val}
                    checked={val === opt.val}
                    onChange={() => setVal(opt.val)}
                  />
                  <span>{t(opt.key)}</span>
                </label>
              ))}
            </fieldset>

            <fieldset className="tabs-dlg-group">
              <legend>{t('appTabsLeader')}</legend>
              {LEADER_OPTIONS.map((opt) => (
                <label key={opt.val} className="tabs-dlg-radio">
                  <input
                    type="radio"
                    name="tab-leader"
                    value={opt.val}
                    checked={leader === opt.val}
                    disabled={val === 'bar'}
                    onChange={() => setLeader(opt.val)}
                  />
                  <span>{t(opt.key)}</span>
                </label>
              ))}
            </fieldset>
          </div>
        </div>

        <div className="tabs-dlg-bar">
          <div className="tabs-dlg-ops">
            <button
              type="button"
              disabled={posTwips === null}
              onClick={handleSet}
            >
              {t('appTabsSet')}
            </button>
            {selectedIdx !== null && (
              <button
                type="button"
                disabled={!selectedDirty || posTwips === null}
                onClick={handleUpdate}
              >
                {t('appTabsUpdate')}
              </button>
            )}
            <button
              type="button"
              disabled={selectedIdx === null}
              onClick={handleClear}
            >
              {t('appTabsClear')}
            </button>
            <button
              type="button"
              disabled={workingStops.length === 0}
              onClick={handleClearAll}
            >
              {t('appTabsClearAll')}
            </button>
          </div>
          <div className="modal-actions">
            <button type="button" className="btn-ghost" onClick={onClose}>
              {t('appCancel')}
            </button>
            <button type="button" className="btn-primary" onClick={handleOk}>
              {t('appOk')}
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}
