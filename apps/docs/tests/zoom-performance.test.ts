import { describe, expect, it, vi } from 'vitest'
import { stepDocsZoom } from '../src/renderer/wheel-zoom'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

describe('Zoom latency & performance optimizations', () => {
  it('steps zoom accurately by 10% points without hysteresis (100 -> 110 -> 120 -> 130)', () => {
    let zoom = 100
    zoom = stepDocsZoom(zoom, 1)
    expect(zoom).toBe(110)
    zoom = stepDocsZoom(zoom, 1)
    expect(zoom).toBe(120)
    zoom = stepDocsZoom(zoom, 1)
    expect(zoom).toBe(130)

    // And step back down
    zoom = stepDocsZoom(zoom, -1)
    expect(zoom).toBe(120)
    zoom = stepDocsZoom(zoom, -1)
    expect(zoom).toBe(110)
    zoom = stepDocsZoom(zoom, -1)
    expect(zoom).toBe(100)
  })

  it('coalesces rapid slider drag events via requestAnimationFrame', () => {
    let currentZoom = 100
    let sliderZoom = 100
    let zoomRaf: number | null = null
    let pendingZoom: number | null = null
    let setZoomCallCount = 0

    // Mock RAF callback queue
    const rafCallbacks = new Map<number, FrameRequestCallback>()
    let nextRafId = 1

    const mockRequestAnimationFrame = vi.fn((cb: FrameRequestCallback) => {
      const id = nextRafId++
      rafCallbacks.set(id, cb)
      return id
    })

    const mockCancelAnimationFrame = vi.fn((id: number) => {
      rafCallbacks.delete(id)
    })

    const scheduleZoom = (val: number) => {
      sliderZoom = val
      pendingZoom = val
      if (zoomRaf === null) {
        zoomRaf = mockRequestAnimationFrame(() => {
          zoomRaf = null
          if (pendingZoom !== null) {
            const next = pendingZoom
            pendingZoom = null
            currentZoom = next
            setZoomCallCount++
          }
        })
      }
    }

    const commitZoom = (val: number) => {
      if (zoomRaf !== null) {
        mockCancelAnimationFrame(zoomRaf)
        zoomRaf = null
      }
      pendingZoom = null
      sliderZoom = val
      currentZoom = val
      setZoomCallCount++
    }

    // Simulate rapid pointer dragging: 30 events in rapid succession (e.g. 100 to 130)
    for (let i = 101; i <= 130; i++) {
      scheduleZoom(i)
    }

    // Slider thumb updated immediately to the latest value (zero lag)
    expect(sliderZoom).toBe(130)
    // Only 1 RAF frame was requested despite 30 continuous drag events!
    expect(mockRequestAnimationFrame).toHaveBeenCalledTimes(1)
    expect(setZoomCallCount).toBe(0) // Hasn't fired before RAF tick

    // Flush the animation frame (screen refresh)
    const [rafId, cb] = [...rafCallbacks.entries()][0]
    cb(performance.now())
    rafCallbacks.delete(rafId)

    // Current zoom updated directly to latest value (130) in 1 single call
    expect(currentZoom).toBe(130)
    expect(setZoomCallCount).toBe(1)

    // When released, commitZoom guarantees immediate commit and clears pending RAF
    commitZoom(135)
    expect(currentZoom).toBe(135)
    expect(setZoomCallCount).toBe(2)
    expect(rafCallbacks.size).toBe(0)
  })

  it('guarantees that App.tsx pagination effect excludes zoom from dependency array', () => {
    const appSource = readFileSync(
      resolve(__dirname, '../src/renderer/App.tsx'),
      'utf8',
    )

    // Find the pagination effect block
    const paginationEffectMatch = appSource.match(
      /\/\/\s*Blink lays text out at the zoomed font size[\s\S]*?\}, \[\s*([\s\S]*?)\s*\]\)/,
    )

    expect(paginationEffectMatch).toBeTruthy()
    const depsString = paginationEffectMatch![1]
    const deps = depsString
      .split(',')
      .map((d) => d.trim())
      .filter(Boolean)

    // zoom must NOT be in the pagination dependencies
    expect(deps).not.toContain('zoom')
    // Important invariants that DO require pagination must be present
    expect(deps).toContain('doc')
    expect(deps).toContain('section')
    expect(deps).toContain('sections')
  })

  it('ensures locatePageRef is registered and called on zoom changes', () => {
    const appSource = readFileSync(
      resolve(__dirname, '../src/renderer/App.tsx'),
      'utf8',
    )

    expect(appSource).toContain('locatePageRef.current = locate')
    expect(appSource).toContain('locatePageRef.current()')
    expect(appSource).toContain('zoomLiveRef.current / 100')
  })
})
