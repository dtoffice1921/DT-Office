import {
  readSections,
  readSectionSettings,
  type HeaderFooter,
  type ParsedDocFull,
  type SectionInfo,
  type SectionSettings,
} from '@dtoffice/docx-engine'
import { editKey, ownHf, parseEditKey, type HfDocStrips, type HfParsedParts } from './hf-sections'

/** the page-setup state an undo step restores (doc attribute `sectionHistory`, as JSON) */
export interface SectionHistorySnapshot {
  section: SectionSettings | null
  sections: SectionInfo[]
  trailingStartType: SectionInfo['startType'] | null
  sectionDirty: boolean
  sectionsDirty: number[]
  mirrorMargins: boolean
  mirrorMarginsDirty: boolean
}

type HfEdits = Record<string, HeaderFooter>

/** moves the document attributes held by undo steps onto a saved file */
export interface DocAttrRebaser {
  /** the value to restore on the saved file; undefined when it cannot come back */
  rebase(attr: string, value: unknown): unknown
  /** the live document's values once the file holds every pending edit */
  saved: Record<string, unknown>
}

/** what was pending over the opened file when it was saved */
export interface SavedDocState {
  sections: SectionInfo[]
  sectionHfEdits: HfEdits
  hfLinks: Record<string, true>
  docStrips: HfDocStrips
  parsed: HfParsedParts
}

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b)

/**
 * Header/footer edits and page setup are undone through document attributes
 * holding what was pending over the file: header/footer content keyed by the
 * section's last block, and the sections with their dirty flags. A save writes
 * the pending state and renumbers the blocks, so each value is restated as what
 * must be pending over the NEW file to show, and save, the same thing.
 */
export function docAttrRebaser(before: SavedDocState, reparsed: ParsedDocFull): DocAttrRebaser {
  const sections = readSections(reparsed)
  const section = readSectionSettings(reparsed)
  const mirrorMargins = reparsed.mirrorMargins ?? false
  const paired = before.sections.length === sections.length
  const ordinal = new Map(before.sections.map((s, i) => [s.lastBlockIndex, i]))

  const hfEdits = (value: HfEdits): HfEdits | undefined => {
    // a deleted own part has no content to put back
    if (!paired || Object.keys(before.hfLinks).length > 0) return undefined
    const out: HfEdits = {}
    const put = (key: string, content: (si: number) => HeaderFooter): boolean => {
      const { sectionEnd, kind, variant } = parseEditKey(key)
      const si = ordinal.get(sectionEnd)
      if (si === undefined) return false
      out[editKey(sections[si]!.lastBlockIndex, kind, variant)] = content(si)
      return true
    }
    for (const [key, edit] of Object.entries(value)) if (!put(key, () => edit)) return undefined
    // edited later and now in the file: what the strip held at that point
    for (const key of Object.keys(before.sectionHfEdits)) {
      if (key in value) continue
      const { kind, variant } = parseEditKey(key)
      const state = { ...before, edits: value, links: {} }
      if (!put(key, (si) => ownHf(state, si, kind, variant)?.value ?? { text: '' })) {
        return undefined
      }
    }
    return out
  }

  const snapshot = (value: SectionHistorySnapshot): SectionHistorySnapshot | undefined => {
    if (!paired || value.sections.length !== sections.length) return undefined
    const last = sections.length - 1
    const next = sections.map((s, i) => ({
      ...s,
      settings: value.sections[i]!.settings,
      startType: value.sections[i]!.startType,
    }))
    const changed = (i: number) =>
      !same(next[i]!.settings, sections[i]!.settings) ||
      next[i]!.startType !== sections[i]!.startType
    return {
      section: value.section,
      sections: next,
      trailingStartType:
        last >= 0 && next[last]!.startType !== sections[last]!.startType
          ? next[last]!.startType
          : null,
      sectionDirty: !same(value.section, section),
      sectionsDirty: next.flatMap((_, i) => (i < last && changed(i) ? [i] : [])),
      mirrorMargins: value.mirrorMargins,
      mirrorMarginsDirty: value.mirrorMargins !== mirrorMargins,
    }
  }

  const clean: SectionHistorySnapshot = {
    section,
    sections,
    trailingStartType: null,
    sectionDirty: false,
    sectionsDirty: [],
    mirrorMargins,
    mirrorMarginsDirty: false,
  }
  return {
    rebase(attr, value) {
      if (value == null) return value
      if (attr === 'hfHistory') return hfEdits(value as HfEdits)
      if (attr === 'sectionHistory') {
        const next = snapshot(JSON.parse(value as string) as SectionHistorySnapshot)
        return next && JSON.stringify(next)
      }
      return value
    },
    saved: { hfHistory: {}, sectionHistory: JSON.stringify(clean) },
  }
}
