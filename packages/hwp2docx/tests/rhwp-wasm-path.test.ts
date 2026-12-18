import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { packagedRhwpWasmPath } from '../src/hwp'

const dirs: string[] = []
function resourcesDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'rhwp-res-'))
  dirs.push(dir)
  return dir
}
function touch(path: string): void {
  mkdirSync(join(path, '..'), { recursive: true })
  writeFileSync(path, '')
}

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true })
})

describe('packagedRhwpWasmPath', () => {
  it("reads the packaged command line's copy of rhwp", () => {
    const res = resourcesDir()
    const cliCopy = join(res, 'cli', 'node_modules', '@rhwp', 'core', 'rhwp_bg.wasm')
    touch(cliCopy)
    touch(join(res, 'wasm', 'rhwp_bg.wasm'))
    expect(packagedRhwpWasmPath(res)).toBe(cliCopy)
  })

  it('falls back to Resources/wasm for an install laid out the older way', () => {
    const res = resourcesDir()
    const oldCopy = join(res, 'wasm', 'rhwp_bg.wasm')
    touch(oldCopy)
    expect(packagedRhwpWasmPath(res)).toBe(oldCopy)
  })
})
