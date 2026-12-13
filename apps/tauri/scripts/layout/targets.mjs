// The documents the layout comparison opens in both engines:
//   truth:<id>   Word truth fixtures with class "render" and their cases
//                (packages/docx-engine/tests/fixtures/truths, as e2e/docs-truths.spec.ts)
//   corpus:<id>  the pagination corpus, with Word's page count and page starts
//                (apps/docs/tests/pagination-corpus/baseline-word.json)
//   sample:<id>  apps/tauri/tests/fixtures/*.docx (the Vietnamese worksheet)
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

export const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '../../../..')

const TRUTHS = join(repoRoot, 'packages/docx-engine/tests/fixtures/truths')
const CORPUS = join(repoRoot, 'apps/docs/tests/pagination-corpus')
const SAMPLES = join(repoRoot, 'apps/tauri/tests/fixtures')

/**
 * @returns {Array<{ id: string, docx: string, cases: object[], title?: string,
 *   status?: string, word?: { pages: number, pageStarts: string[] } }>}
 */
export function layoutTargets({ only = null } = {}) {
  const targets = []
  for (const dir of readdirSync(TRUTHS, { withFileTypes: true })) {
    const file = join(TRUTHS, dir.name, 'truth.json')
    if (!dir.isDirectory() || !existsSync(file)) continue
    const truth = JSON.parse(readFileSync(file, 'utf8'))
    if (truth.class !== 'render') continue
    targets.push({
      id: `truth:${truth.id}`,
      title: truth.title,
      status: truth.status,
      docx: join(TRUTHS, dir.name, truth.docx ?? 'probe.docx'),
      cases: truth.cases,
    })
  }
  const word = JSON.parse(readFileSync(join(CORPUS, 'baseline-word.json'), 'utf8'))
  for (const name of readdirSync(join(CORPUS, 'docx'))) {
    if (!name.endsWith('.docx')) continue
    const stem = basename(name, '.docx')
    const baseline = word[stem]
    targets.push({
      id: `corpus:${stem}`,
      docx: join(CORPUS, 'docx', name),
      cases: [],
      ...(baseline && !baseline.error
        ? { word: { pages: baseline.pages, pageStarts: baseline.pageStarts } }
        : {}),
    })
  }
  for (const name of readdirSync(SAMPLES)) {
    if (!name.endsWith('.docx')) continue
    targets.push({ id: `sample:${basename(name, '.docx')}`, docx: join(SAMPLES, name), cases: [] })
  }
  targets.sort((a, b) => a.id.localeCompare(b.id))
  if (!only) return targets
  const wanted = only
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean)
  return targets.filter((t) => wanted.some((w) => t.id.includes(w)))
}

/** `--name value` command line options */
export function option(name, fallback = null) {
  const i = process.argv.indexOf(`--${name}`)
  return i >= 0 && process.argv[i + 1] ? process.argv[i + 1] : fallback
}
