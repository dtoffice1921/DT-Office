import {
  applySectionSettings,
  applySectionStartType,
  sectionFromSectPr,
  type SectionInfo,
  type SectionSettings,
} from '@dtoffice/docx-engine'
import { Fragment, type Slice, type Node as PmNode } from '@tiptap/pm/model'
import type { EditorState } from '@tiptap/pm/state'

const layoutAttr = 'data-dt-page-layout'
const layouts = new WeakMap<Fragment, string>()

// The HTML flavour survives a trip through the OS clipboard to a new window.
// Keep geometry on the copied fragment only, never on every live paragraph.
export function copyPageLayout(
  slice: Slice,
  state: EditorState,
  section: SectionSettings | null,
  mirror: boolean,
  sections: readonly SectionInfo[] = [],
) {
  const { from, to } = state.selection
  const size = state.doc.content.size
  if (
    section &&
    from <= 1 &&
    to >= size - 1 &&
    slice.content.childCount === state.doc.childCount &&
    (from === 0 || state.doc.firstChild?.isTextblock) &&
    (to === size || state.doc.lastChild?.isTextblock)
  ) {
    const breaks: Array<{ at: number; settings: SectionSettings; startType: string }> = []
    // Position by top-level block, never by an id from the donor file.
    if (sections.length > 1) {
      state.doc.forEach((node, _pos, at) => {
        const sec = sections[breaks.length]
        if (!sec || breaks.length >= sections.length - 1) return
        if (
          sec.pendingBreak
            ? node.attrs.genXml?.includes(sec.sectPrXml)
            : node.attrs.docxIndex === sec.lastBlockIndex
        )
          breaks.push({ at, settings: sec.settings, startType: sec.startType })
      })
    }
    layouts.set(
      slice.content,
      JSON.stringify({ ...section, mirror, breaks, startType: sections.at(-1)?.startType }, [
        'mirror',
        'breaks',
        'at',
        'settings',
        'startType',
        'pageWidth',
        'pageHeight',
        'orientation',
        'marginLeft',
        'marginRight',
        'marginTop',
        'marginBottom',
        'marginTopFixed',
        'marginBottomFixed',
        'headerDist',
        'footerDist',
        'columns',
        'colSpace',
        'colWidths',
      ]),
    )
  }
  return slice
}

export function writePageLayout(fragment: Fragment, dom: HTMLElement | DocumentFragment) {
  const layout = layouts.get(fragment)
  if (!layout) return
  layouts.delete(fragment)
  dom.firstElementChild?.setAttribute(layoutAttr, layout)
}

// Treat clipboard data as untrusted. Only accept bounded numeric settings,
// never section XML, relationship ids or the source document's save anchors.
export function pastedPageLayout(
  body: HTMLElement,
  state: EditorState,
  blank: boolean,
  target: SectionSettings | null,
) {
  if (
    !blank ||
    !target ||
    state.doc.childCount !== 1 ||
    !state.doc.firstChild?.isTextblock ||
    state.doc.firstChild.content.size !== 0
  )
    return null
  const raw = body.querySelector(`[${layoutAttr}][data-pm-slice]`)?.getAttribute(layoutAttr)
  if (!raw || raw.length > 512 * 1024) return null
  try {
    const data = JSON.parse(raw)
    const section = readGeometry(data, target)
    if (!section || !Array.isArray(data.breaks) || data.breaks.length > 1024) return null
    const breaks: Array<{
      at: number
      settings: SectionSettings
      startType: SectionInfo['startType']
    }> = []
    for (const item of data.breaks) {
      const settings = readGeometry(item.settings, target)
      if (!settings || !Number.isInteger(item.at) || item.at <= (breaks.at(-1)?.at ?? -1))
        return null
      breaks.push({ at: item.at, settings, startType: startType(item.startType) })
    }
    return { section, mirror: data.mirror === true, breaks, startType: startType(data.startType) }
  } catch {
    return null
  }
}

function startType(value: unknown): SectionInfo['startType'] {
  return value === 'continuous' ||
    value === 'oddPage' ||
    value === 'evenPage' ||
    value === 'nextColumn'
    ? value
    : 'nextPage'
}

function readGeometry(v: SectionSettings, target: SectionSettings): SectionSettings | null {
  const length = (n: unknown): n is number =>
    typeof n === 'number' && Number.isInteger(n) && n >= 0 && n <= 31680
  if (
    ![v.pageWidth, v.pageHeight, v.marginLeft, v.marginRight, v.marginTop, v.marginBottom].every(
      length,
    ) ||
    v.pageWidth <= v.marginLeft + v.marginRight ||
    v.pageHeight <= v.marginTop + v.marginBottom ||
    !['landscape', 'portrait'].includes(v.orientation) ||
    !Number.isInteger(v.columns) ||
    v.columns < 1 ||
    v.columns > 45
  )
    return null
  const section: SectionSettings = {
    ...target,
    pageWidth: v.pageWidth,
    pageHeight: v.pageHeight,
    orientation: v.orientation,
    marginLeft: v.marginLeft,
    marginRight: v.marginRight,
    marginTop: v.marginTop,
    marginBottom: v.marginBottom,
    marginTopFixed: v.marginTopFixed === true,
    marginBottomFixed: v.marginBottomFixed === true,
    headerDist: length(v.headerDist) ? v.headerDist : target.headerDist,
    footerDist: length(v.footerDist) ? v.footerDist : target.footerDist,
    columns: v.columns,
    colSpace: length(v.colSpace) ? v.colSpace : undefined,
    colWidths:
      Array.isArray(v.colWidths) && v.colWidths.length === v.columns && v.colWidths.every(length)
        ? v.colWidths
        : undefined,
  }
  return section
}

// Recreate section boundaries with fresh, geometry-only OOXML. A section may
// end on an ordinary paragraph containing text, or a dedicated break chip.
export function restorePageBreaks(
  content: Fragment,
  layout: NonNullable<ReturnType<typeof pastedPageLayout>>,
  target: SectionInfo,
) {
  const last = { ...target, settings: layout.section, startType: layout.startType }
  if (!layout.breaks.length || layout.breaks.at(-1)!.at >= content.childCount)
    return { content, sections: [last] }
  const nodes: PmNode[] = []
  const sections: SectionInfo[] = []
  content.forEach((node, _pos, index) => {
    const boundary = layout.breaks[sections.length]
    if (boundary?.at !== index) {
      nodes.push(node)
      return
    }
    if (node.type.name !== 'docProtected' || node.attrs.label !== 'Section break paragraph')
      nodes.push(node)
    const xml = applySectionStartType(
      applySectionSettings('<w:sectPr><w:pgSz/><w:pgMar/></w:sectPr>', boundary.settings),
      boundary.startType,
    )
    // Pasted blocks have no original indices. Reserve distinct keys before the first original.
    const key = (sections.length + 1) / (layout.breaks.length + 1) - 1
    sections.push({ ...sectionFromSectPr(xml, 0, key), pendingBreak: true })
    nodes.push(
      node.type.schema.nodes.docProtected.create({
        blockType: 'passthrough',
        label: 'Section break paragraph',
        previewText: '',
        genXml: `<w:p><w:pPr>${xml}</w:pPr></w:p>`,
      }),
    )
  })
  return { content: Fragment.from(nodes), sections: [...sections, last] }
}
