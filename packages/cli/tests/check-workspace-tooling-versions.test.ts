import { spawnSync } from 'node:child_process'
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'

const SCRIPT = resolve(__dirname, '../../../tools/check-workspace-tooling-versions.mjs')
const tempDirs: string[] = []

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('check-workspace-tooling-versions', () => {
  it('passes against the current monorepo workspaces', () => {
    const res = spawnSync(process.execPath, [SCRIPT], { encoding: 'utf8' })
    expect(res.status).toBe(0)
    expect(res.stdout).toContain('check-workspace-tooling-versions: OK')
    expect(res.stdout).toContain('typescript=^5.9.3 (31 workspaces)')
    expect(res.stdout).toContain('vitest=^4.1.12 (31 workspaces)')
  })

  it('exits 1 and reports conflicting workspace ranges', () => {
    const dir = mkdtempSync(join(tmpdir(), 'tooling-ver-mismatch-'))
    tempDirs.push(dir)
    mkdirSync(join(dir, 'apps/a'), { recursive: true })
    mkdirSync(join(dir, 'packages/b'), { recursive: true })
    writeFileSync(
      join(dir, 'apps/a/package.json'),
      JSON.stringify({ name: '@test/a', devDependencies: { typescript: '^5.9.3', vite: '^7.3.7' } }),
    )
    writeFileSync(
      join(dir, 'packages/b/package.json'),
      JSON.stringify({ name: '@test/b', devDependencies: { typescript: '^5.8.0', vite: '^7.3.7' } }),
    )

    const res = spawnSync(process.execPath, [SCRIPT, '--root', dir], { encoding: 'utf8' })
    expect(res.status).toBe(1)
    expect(res.stderr).toContain('typescript:')
    expect(res.stderr).toContain('^5.9.3')
    expect(res.stderr).toContain('^5.8.0')
  })
})
