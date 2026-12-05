/**
 * Audience show window — the presenter view's external-screen full-screen playback end
 * (?mode=audience entry).
 *
 * When the main process creates this window it has already shared the presenter's document
 * session with this webContents, so read-only IPC pulls RenderSlide/animations/transitions and
 * sees the in-memory document. State is fully passive: the presenter broadcasts ShowSyncState
 * (absolute state) and this side seeks idempotently; forward page turns play the transition
 * effect (including morph tweens), ink/laser mirror the presenter.
 * Navigation input (clicks/→ etc.) is sent back for presenter arbitration (audienceNav); Esc ends
 * the whole show.
 */
import React, { useEffect, useRef, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { AnimationItem, ShapeKey, ShowSyncState, TransitionKind } from '../../shared/ipc'
import { AnimatedSlideStage, useAnimPlayer } from './AnimatedSlide'
import { ShowMediaLayer } from './ShowMediaLayer'
import { useI18n } from '../i18n/locale'
import { MorphStage } from './MorphStage'
import { InkLayer, type InkStroke } from './ShowInk'
import { mergeBroadcastUpdate } from '../../shared/slide-update'
import { collectRenderSlideImageUrls, createImageLoader } from '../image-loader'

const ANIMATED = ['fade', 'push', 'wipe', 'split', 'circle'] as const

/** dataUrl → HTMLImageElement via shared createImageLoader (supports chart/table fills, bullets, and EMF/WMF rasterization) */
function useSlideImages(slides: RenderSlide[] | null): Map<string, HTMLImageElement> {
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  const loaderRef = useRef<ReturnType<typeof createImageLoader> | null>(null)
  useEffect(() => {
    if (!slides || slides.length === 0) return
    const urls = collectRenderSlideImageUrls(slides)
    if (!loaderRef.current) {
      loaderRef.current = createImageLoader((entries) => {
        setImages((prev) => {
          const m = new Map(prev)
          for (const [k, v] of entries) m.set(k, v)
          return m
        })
      })
    }
    loaderRef.current.load(urls)
  }, [slides])
  useEffect(
    () => () => {
      loaderRef.current?.dispose()
      loaderRef.current = null
    },
    [],
  )
  return images
}

export function AudienceView() {
  const { t } = useI18n()
  const [slides, setSlides] = useState<RenderSlide[] | null>(null)
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight })
  const images = useSlideImages(slides)
  const [sync, setSync] = useState<ShowSyncState | null>(null)
  const [allAnims, setAllAnims] = useState<AnimationItem[][] | null>(null)
  const transRef = useRef<TransitionKind[]>([])
  const keysRef = useRef<ShapeKey[][]>([])
  const [anim, setAnim] = useState<{ kind: TransitionKind; nonce: number }>({
    kind: 'none',
    nonce: 0,
  })
  const [morph, setMorph] = useState<{ fromIdx: number; toIdx: number; nonce: number } | null>(null)
  const [strokes, setStrokes] = useState<InkStroke[]>([])
  const [laser, setLaser] = useState<{ x: number; y: number } | null>(null)

  // Document load: session already shared; retry covers the occasional timing where the window beats the sharing
  useEffect(() => {
    let stop = false
    const tryLoad = (attempt: number) => {
      void window.slidesApi.getRenderSlides().then((r) => {
        if (stop) return
        if (r && r.length > 0) setSlides(r)
        else if (attempt < 20) window.setTimeout(() => tryLoad(attempt + 1), 250)
      })
    }
    tryLoad(0)
    return () => {
      stop = true
    }
  }, [])

  // Mid-show edits from the presenter window arrive as shared-session broadcasts.
  // The sync cursor doesn't change on a content edit, so clear it: once the
  // reloaded animation lists land, the seek effect re-aligns the player against
  // the fresh deck instead of keeping stale animation state.
  useEffect(
    () =>
      window.slidesApi.onDeckChanged?.(({ slides: all, order }) => {
        if ((order?.length ?? all.length) === 0) return
        cursorRef.current = ''
        setSlides((current) =>
          order
            ? mergeBroadcastUpdate(current, { slides: all, order }, () => {
                void window.slidesApi
                  .getRenderSlides()
                  .then((slides) => {
                    if (slides) setSlides(slides)
                  })
                  .catch((error) => console.error('Failed to refresh audience deck:', error))
              })
            : all,
        )
      }),
    [],
  )

  useEffect(() => {
    if (!slides) return
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getTransition(i))).then((kinds) => {
      if (!cancelled) transRef.current = kinds
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getAnimations(i))).then((lists) => {
      if (!cancelled) setAllAnims(lists)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getShapeKeys(i))).then((keys) => {
      if (!cancelled) keysRef.current = keys
    })
    return () => {
      cancelled = true
    }
  }, [slides])

  useEffect(() => {
    const offSync = window.slidesApi.onShowSync(setSync)
    const offInk = window.slidesApi.onShowInk((ev) => {
      if (ev.type === 'clear') {
        setStrokes([])
        setLaser(null)
      } else if (ev.type === 'laser') {
        setLaser(ev.x < 0 ? null : { x: ev.x, y: ev.y })
      } else if (ev.type === 'stroke-start') {
        setStrokes((ss) => [...ss, { color: ev.color, points: [ev.x, ev.y] }])
      } else if (ev.type === 'stroke-move') {
        setStrokes((ss) => {
          const last = ss[ss.length - 1]
          if (!last) return ss
          return [...ss.slice(0, -1), { ...last, points: [...last.points, ev.x, ev.y] }]
        })
      }
    })
    // When mounted after the presenter's first broadcast, snapshot the current state
    void window.slidesApi.audienceReady().then((s) => {
      if (s) setSync((prev) => prev ?? s)
    })
    return () => {
      offSync()
      offInk()
    }
  }, [])

  useEffect(() => {
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight })
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  // Navigation input sent back to the presenter (this side doesn't change state); Esc ends the whole show
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault()
        window.slidesApi.audienceNav('exit')
      } else if (
        e.key === 'ArrowRight' ||
        e.key === 'ArrowDown' ||
        e.key === ' ' ||
        e.key === 'Enter' ||
        e.key === 'PageDown'
      ) {
        e.preventDefault()
        window.slidesApi.audienceNav('next')
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp' || e.key === 'PageUp') {
        e.preventDefault()
        window.slidesApi.audienceNav('prev')
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  const slide = sync && slides ? slides[sync.idx] : null
  const player = useAnimPlayer(slide?.heightPx ?? 540, slide?.widthPx ?? 960)

  // Apply synced state: animation cursor seek alignment; play the transition effect on page turns (forward only)
  const shownRef = useRef(-1)
  const cursorRef = useRef('')
  useEffect(() => {
    if (!sync || !slides || !allAnims) return
    const cursor = `${sync.idx}:${sync.played}:${sync.playing}`
    if (cursor !== cursorRef.current) {
      cursorRef.current = cursor
      // Same page: media steps reached since the last cursor still fire; a forward page turn
      // fires everything as reached; landing backwards on a played page fires nothing
      player.seek(
        allAnims[sync.idx] ?? [],
        sync.played,
        sync.playing,
        shownRef.current === sync.idx ? 'keep' : sync.fresh ? 'fresh' : 'all',
      )
    }
    if (shownRef.current !== sync.idx) {
      const from = shownRef.current
      shownRef.current = sync.idx
      let kind: TransitionKind = 'none'
      if (sync.fresh && from >= 0) {
        kind = transRef.current[sync.idx] ?? 'none'
        if (kind === 'random') kind = ANIMATED[Math.floor(Math.random() * ANIMATED.length)]!
      }
      if (kind === 'morph' && from >= 0 && from !== sync.idx) {
        setMorph((m) => ({ fromIdx: from, toIdx: sync.idx, nonce: (m?.nonce ?? 0) + 1 }))
        setAnim((a) => ({ kind: 'none', nonce: a.nonce + 1 }))
      } else {
        if (kind === 'morph') kind = 'fade'
        setMorph(null)
        setAnim((a) => ({ kind, nonce: a.nonce + 1 }))
      }
      setStrokes([])
      setLaser(null)
    }
    // player.seek has a stable reference
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sync, slides, allAnims])

  if (!slide || !sync) {
    return <div className="slideshow" />
  }

  const fitW = Math.round(Math.min(size.w, (size.h * slide.widthPx) / slide.heightPx))
  const fitH = Math.round((fitW * slide.heightPx) / slide.widthPx)

  return (
    <div
      className="slideshow"
      onClick={() => window.slidesApi.audienceNav('next')}
      onContextMenu={(e) => {
        e.preventDefault()
        window.slidesApi.audienceNav('prev')
      }}
    >
      {sync.ended ? (
        <div className="ss-end">{t('paneShowEnded')}</div>
      ) : (
        <div className="ss-stagebox" style={{ width: fitW, height: fitH }}>
          {morph && slides![morph.fromIdx] && slides![morph.toIdx] ? (
            <div key={`morph-${morph.nonce}`} className="ss-frame">
              <MorphStage
                from={slides![morph.fromIdx]!}
                to={slides![morph.toIdx]!}
                fromKeys={keysRef.current[morph.fromIdx] ?? []}
                toKeys={keysRef.current[morph.toIdx] ?? []}
                images={images}
                width={fitW}
                onDone={() => setMorph(null)}
              />
            </div>
          ) : (
            <div
              key={anim.nonce}
              className={`ss-frame${anim.kind !== 'none' ? ` ss-anim-${anim.kind}` : ''}`}
            >
              <div style={{ position: 'relative', width: fitW, margin: '0 auto' }}>
                <AnimatedSlideStage
                  slide={slide}
                  images={images}
                  width={fitW}
                  states={player.states}
                />
                <ShowMediaLayer
                  key={sync.idx}
                  slide={slide}
                  slideIndex={sync.idx}
                  width={fitW}
                  commands={player.mediaCmds}
                  epoch={player.epoch}
                  mediaBase={player.mediaBase}
                  interactive={false}
                />
              </div>
            </div>
          )}
          <InkLayer strokes={strokes} laser={laser} width={fitW} height={fitH} />
        </div>
      )}
      {!sync.ended && (sync.black || sync.white) && (
        <div className={sync.black ? 'ss-black' : 'ss-white'} />
      )}
    </div>
  )
}
