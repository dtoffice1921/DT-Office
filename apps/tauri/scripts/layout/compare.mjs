// Put the Tauri (WebKit) and Electron (Chromium) layout probes side by side,
// and next to Word where the fixture knows Word's answer.
//
//   node compare.mjs --tauri tauri.json --electron electron.json --out layout.md [--json summary.json]
//
// Either input may be missing (only that engine's column is then filled).
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { layoutTargets, option } from './targets.mjs'

const load = (file) =>
  file && existsSync(file) ? (JSON.parse(readFileSync(file, 'utf8')).results ?? {}) : null
const tauri = load(option('tauri'))
const electron = load(option('electron'))
const out = option('out', 'layout.md')
const jsonOut = option('json')

/** pass rule and tolerance per case kind, as e2e/docs-truths.spec.ts asserts them */
export function passes(c, got) {
  if (got === null || got === undefined) return false
  const tol = (fallback) => c.tol ?? fallback
  const near = (a, b, t) => typeof a === 'number' && Math.abs(a - b) <= t
  switch (c.kind) {
    case 'pages':
    case 'blockPage':
    case 'headerInkInClip':
      return got === c.expect
    case 'headerTextTopPt':
      return typeof got === 'number' && Math.abs(got - c.expect) < tol(0.6)
    case 'pageTextTopPt':
    case 'pageTextTopDeltaPt':
    case 'nestedTableTopPt':
    case 'mathLinePt':
      return near(got, c.expect, tol(0.6))
    case 'blockTopDeltaPt':
    case 'textTopDeltaPt':
    case 'blockHeightPt':
      return near(got, c.expect, tol(0.2))
    case 'tableHeightPt':
      return near(got, c.expect, tol(2))
    case 'gridLineBox':
      return near(got, c.expect, 0.02 * 0.75)
    case 'rowHeightsPt':
      return (
        Array.isArray(got) &&
        got.length === c.expect.length &&
        got.every((v, i) => near(v, c.expect[i], tol(0.6)))
      )
    case 'pictureBoxPt':
      return ['x', 'right'].every(
        (k) => c.expect[k] === undefined || near(got?.[k], c.expect[k], tol(0.6)),
      )
    default:
      return false
  }
}

/** largest numeric distance between two measurements of one case */
function distance(a, b) {
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b)
  if (Array.isArray(a) && Array.isArray(b)) {
    if (a.length !== b.length) return Infinity
    return Math.max(0, ...a.map((v, i) => distance(v, b[i])))
  }
  if (a && b && typeof a === 'object' && typeof b === 'object') {
    return Math.max(0, ...Object.keys(a).map((k) => distance(a[k], b[k])))
  }
  return a === b ? 0 : Infinity
}

const norm = (s) =>
  String(s ?? '')
    .replace(/\s+/g, '')
    .slice(0, 20)
const sameStart = (a, b) => {
  const x = norm(a)
  const y = norm(b)
  if (!x || !y) return x === y
  const n = Math.min(x.length, y.length, 15)
  return x.slice(0, n) === y.slice(0, n)
}

function blockDiff(a, b) {
  if (!a?.blocks || !b?.blocks) return null
  const byIndex = new Map(b.blocks.filter((x) => x[0] !== null).map((x) => [x[0], x]))
  let maxTop = 0
  let maxHeight = 0
  let compared = 0
  for (const [idx, top, height] of a.blocks) {
    const other = byIndex.get(idx)
    if (idx === null || !other) continue
    compared++
    maxTop = Math.max(maxTop, Math.abs(top - other[1]))
    maxHeight = Math.max(maxHeight, Math.abs(height - other[2]))
  }
  return { compared, maxTop, maxHeight }
}

const fmt = (v) => {
  if (v === null || v === undefined) return '–'
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : v.toFixed(2)
  if (Array.isArray(v)) return `[${v.map(fmt).join(', ')}]`
  if (typeof v === 'object')
    return Object.entries(v)
      .map(([k, x]) => `${k} ${fmt(x)}`)
      .join(', ')
  return String(v)
}

const docs = []
const caseRows = []
const tally = {
  documents: 0,
  measuredBoth: 0,
  samePages: 0,
  sameStarts: 0,
  blocksWithin05: 0,
  blocksWithin2: 0,
  cases: 0,
  electronPass: 0,
  tauriPass: 0,
  tauriOnlyFail: 0,
  tauriOnlyPass: 0,
  wordPages: 0,
  wordPagesElectron: 0,
  wordPagesTauri: 0,
  errors: { tauri: 0, electron: 0 },
}

for (const target of layoutTargets()) {
  const t = tauri?.[target.id]
  const e = electron?.[target.id]
  if (!t && !e) continue
  tally.documents++
  if (t?.error) tally.errors.tauri++
  if (e?.error) tally.errors.electron++
  const both = t && e && !t.error && !e.error
  const pagesCase = target.cases.find((c) => c.kind === 'pages')
  const wordPages = target.word?.pages ?? pagesCase?.expect ?? null
  const row = {
    id: target.id,
    wordPages,
    electronPages: e?.error ? null : (e?.pages ?? null),
    tauriPages: t?.error ? null : (t?.pages ?? null),
    startsSame: null,
    blocks: null,
    tauriError: t?.error ?? null,
    electronError: e?.error ?? null,
    remeasure: { tauri: t?.remeasureStable ?? null, electron: e?.remeasureStable ?? null },
  }
  if (wordPages !== null) {
    tally.wordPages++
    if (row.electronPages === wordPages) tally.wordPagesElectron++
    if (row.tauriPages === wordPages) tally.wordPagesTauri++
  }
  if (both) {
    tally.measuredBoth++
    if (t.pages === e.pages) tally.samePages++
    const starts = t.pageStarts.filter((s, i) => sameStart(s, e.pageStarts[i])).length
    row.startsSame = `${starts}/${Math.max(t.pageStarts.length, e.pageStarts.length)}`
    if (t.pages === e.pages && starts === t.pageStarts.length) tally.sameStarts++
    row.blocks = blockDiff(t, e)
    if (row.blocks && row.blocks.maxTop <= 0.5) tally.blocksWithin05++
    if (row.blocks && row.blocks.maxTop <= 2) tally.blocksWithin2++
  }
  if (target.word?.pageStarts && t?.pageStarts) {
    row.wordStartsTauri = `${t.pageStarts.filter((s, i) => sameStart(s, target.word.pageStarts[i])).length}/${target.word.pageStarts.length}`
  }
  if (target.word?.pageStarts && e?.pageStarts) {
    row.wordStartsElectron = `${e.pageStarts.filter((s, i) => sameStart(s, target.word.pageStarts[i])).length}/${target.word.pageStarts.length}`
  }
  docs.push(row)

  target.cases.forEach((c, i) => {
    if (c.status === 'failing' || target.status === 'failing') return
    const tg = t?.cases?.[i]
    const eg = e?.cases?.[i]
    const tPass = tg ? passes(c, tg.got) : null
    const ePass = eg ? passes(c, eg.got) : null
    tally.cases++
    if (ePass) tally.electronPass++
    if (tPass) tally.tauriPass++
    if (ePass && tPass === false) tally.tauriOnlyFail++
    if (tPass && ePass === false) tally.tauriOnlyPass++
    caseRows.push({
      id: target.id,
      kind: c.kind,
      note: c.note,
      expect: c.expect,
      electron: eg?.error ? `error: ${eg.error}` : eg?.got,
      tauri: tg?.error ? `error: ${tg.error}` : tg?.got,
      ePass,
      tPass,
      gap: eg && tg ? distance(eg.got, tg.got) : null,
    })
  })
}

const pct = (a, b) => (b ? `${a}/${b} (${Math.round((a / b) * 100)}%)` : '–')
const lines = []
lines.push('## Docs layout: Tauri (WebKit) vs Electron (Chromium)')
lines.push('')
lines.push('| Measure | Result |')
lines.push('| --- | --- |')
lines.push(`| Documents measured | ${tally.documents} (in both engines: ${tally.measuredBoth}) |`)
lines.push(`| Same page count as Electron | ${pct(tally.samePages, tally.measuredBoth)} |`)
lines.push(
  `| Same page count and every page starts with the same text | ${pct(tally.sameStarts, tally.measuredBoth)} |`,
)
lines.push(
  `| Every block within 0.5 pt of Electron | ${pct(tally.blocksWithin05, tally.measuredBoth)} |`,
)
lines.push(
  `| Every block within 2 pt of Electron | ${pct(tally.blocksWithin2, tally.measuredBoth)} |`,
)
lines.push(
  `| Page count equal to Word (documents with a Word answer) | Electron ${pct(tally.wordPagesElectron, tally.wordPages)}, Tauri ${pct(tally.wordPagesTauri, tally.wordPages)} |`,
)
lines.push(
  `| Word truth cases passed | Electron ${pct(tally.electronPass, tally.cases)}, Tauri ${pct(tally.tauriPass, tally.cases)} |`,
)
lines.push(`| Cases Electron passes and Tauri fails | ${tally.tauriOnlyFail} |`)
lines.push(`| Cases Tauri passes and Electron fails | ${tally.tauriOnlyPass} |`)
lines.push(`| Runs that failed | Tauri ${tally.errors.tauri}, Electron ${tally.errors.electron} |`)
lines.push('')
lines.push('### Per document')
lines.push('')
lines.push(
  '| Document | Pages Word | Pages Electron | Pages Tauri | Page starts equal | Max block top diff (pt) | Max block height diff (pt) | Note |',
)
lines.push('| --- | --- | --- | --- | --- | --- | --- | --- |')
for (const d of docs) {
  const note = [
    d.tauriError ? `Tauri: ${d.tauriError}` : '',
    d.electronError ? `Electron: ${d.electronError}` : '',
    d.wordStartsTauri
      ? `vs Word starts: Electron ${d.wordStartsElectron ?? '–'}, Tauri ${d.wordStartsTauri}`
      : '',
    d.remeasure.tauri === false ? 'Tauri re-measure moved' : '',
  ]
    .filter(Boolean)
    .join('; ')
    .replace(/\|/g, '/')
    .slice(0, 200)
  lines.push(
    `| ${d.id} | ${fmt(d.wordPages)} | ${fmt(d.electronPages)} | ${fmt(d.tauriPages)} | ${d.startsSame ?? '–'} | ${d.blocks ? fmt(d.blocks.maxTop) : '–'} | ${d.blocks ? fmt(d.blocks.maxHeight) : '–'} | ${note} |`,
  )
}
lines.push('')
lines.push('### Word truth cases where the engines disagree')
lines.push('')
lines.push('| Fixture | Case | Word | Electron | Tauri | Electron ok | Tauri ok |')
lines.push('| --- | --- | --- | --- | --- | --- | --- |')
const disagreements = caseRows.filter((r) => r.ePass !== r.tPass || (r.gap ?? 0) > 0.6)
for (const r of disagreements) {
  lines.push(
    `| ${r.id} | ${r.kind}${r.note ? ` (${String(r.note).slice(0, 60).replace(/\|/g, '/')})` : ''} | ${fmt(r.expect)} | ${fmt(r.electron)} | ${fmt(r.tauri)} | ${r.ePass === null ? '–' : r.ePass ? 'yes' : 'no'} | ${r.tPass === null ? '–' : r.tPass ? 'yes' : 'no'} |`,
  )
}
if (disagreements.length === 0) lines.push('| (none) | | | | | | |')

writeFileSync(out, `${lines.join('\n')}\n`)
if (jsonOut) writeFileSync(jsonOut, JSON.stringify({ tally, docs, cases: caseRows }, null, 1))
console.log(lines.slice(0, 16).join('\n'))
