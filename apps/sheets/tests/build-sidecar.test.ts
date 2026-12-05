import { spawnSync } from 'node:child_process'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'

const tempDirs: string[] = []

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('sheets scripts/build-sidecar.mjs', () => {
  it('skips cleanly without POSIX shell commands when cargo is absent on PATH', () => {
    const emptyBin = mkdtempSync(join(tmpdir(), 'sheets-no-cargo-'))
    tempDirs.push(emptyBin)
    const scriptPath = resolve(__dirname, '../scripts/build-sidecar.mjs')
    const res = spawnSync(process.execPath, [scriptPath], {
      encoding: 'utf8',
      env: { ...process.env, PATH: emptyBin },
    })
    expect(res.status).toBe(0)
    expect(res.stdout).toContain('[sheets] cargo not found, skipping native:build')
  })

  it('fails cleanly with exit status 1 when cargo is absent and GENOFFICE_REQUIRE_NATIVE=1', () => {
    const emptyBin = mkdtempSync(join(tmpdir(), 'sheets-require-cargo-'))
    tempDirs.push(emptyBin)
    const scriptPath = resolve(__dirname, '../scripts/build-sidecar.mjs')
    const res = spawnSync(process.execPath, [scriptPath], {
      encoding: 'utf8',
      env: { ...process.env, PATH: emptyBin, GENOFFICE_REQUIRE_NATIVE: '1' },
    })
    expect(res.status).toBe(1)
    expect(res.stderr).toContain('GENOFFICE_REQUIRE_NATIVE=1')
  })
})
