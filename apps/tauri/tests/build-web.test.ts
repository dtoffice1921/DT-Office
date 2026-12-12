// @vitest-environment node
import { describe, expect, it } from 'vitest'
// @ts-expect-error plain .mjs build script without type declarations
import { patchCsp } from '../scripts/build-web.mjs'

describe('patchCsp', () => {
  it('adds the Tauri IPC origins to connect-src once', () => {
    const html = `<meta content="default-src 'self'; connect-src 'self' ws://localhost:*; frame-src x:" />`
    const once = patchCsp(html)
    expect(once).toContain("connect-src 'self' ws://localhost:* ipc: http://ipc.localhost;")
    expect(patchCsp(once)).toBe(once)
  })
})
