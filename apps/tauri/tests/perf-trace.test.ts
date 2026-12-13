import { describe, expect, it } from 'vitest'
import { perfEnabled, perfSpan, perfStart } from '../src/compat/perf-trace'

describe('perf-trace', () => {
  it('stays off and does nothing outside a Tauri webview', () => {
    expect(perfEnabled()).toBe(false)
    expect(perfStart()).toBe(0)
    expect(() => perfSpan('ipc', 0, 'channel=docs:save')).not.toThrow()
  })
})
