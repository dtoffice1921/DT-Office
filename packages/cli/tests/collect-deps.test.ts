import { describe, expect, it } from 'vitest'
// @ts-expect-error -- plain ESM build helper
import { shouldCopyRuntimeDepEntry } from '../collect-deps.mjs'

describe('cli collect-deps runtime filter', () => {
  it('keeps runtime JS, WASM, JSON, CSS, and license files', () => {
    expect(shouldCopyRuntimeDepEntry('')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('package.json')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('lib/jsdom/browser/default-stylesheet.css')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('lib/generated/idl/History.js')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('dist/index.js')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('rhwp_bg.wasm')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('LICENSE.txt')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('LICENCE.md')).toBe(true)
    expect(shouldCopyRuntimeDepEntry('NOTICE.md')).toBe(true)
  })

  it('drops sourcemaps, TypeScript declarations, docs, and test directories', () => {
    expect(shouldCopyRuntimeDepEntry('dist/index.js.map')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('dist/index.d.ts')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('dist/index.d.mts')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('dist/index.d.cts')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('README.md')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('CHANGELOG.md')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('docs/guide.html')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('test/unit.js')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('dist/foo.test.js')).toBe(false)
    expect(shouldCopyRuntimeDepEntry('dist/foo.spec.mjs')).toBe(false)
  })
})
