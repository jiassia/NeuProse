import { speakingPlan } from '../../shared/speaking-plan'
import { formatClock } from '../slideshow-utils'
import { V2Icon } from '@neuprose/ui'
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { RenderSlide } from '@neuprose/pptx-render'
import type { AnimationItem, ShowSyncState } from '../../shared/ipc'
import { AnimatedSlideStage, useAnimPlayer } from './AnimatedSlide'
import { ShowMediaLayer } from './ShowMediaLayer'
import { useI18n } from '../i18n/locale'
import { SlideThumb } from '../SlideThumb'
import { InkLayer, type InkStroke } from './ShowInk'
import {
  gotoPosition,
  INITIAL_SHOW_KEYS,
  reduceAudienceNav,
  reduceShowKey,
  toggleScreen,
  type ShowKeyState,
  type ShowScreen,
} from '../show-keys'
import { liftShowCurtain } from '../show-actions'
import { CANVAS_COLORS } from '../canvas-colors'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const SIDE_W = 340
const TOP_H = 44
const TIMER_H = 40
const BOTTOM_H = 56
const FILM_H = 118

const PEN_COLOR = CANVAS_COLORS.presenterPen

function fmtElapsed(sec: number): string {
  const m = Math.floor(sec / 60)
  const s = sec % 60
  return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`
}

function fmtWallClock(): string {
  const d = new Date()
  return `${d.getHours()}:${String(d.getMinutes()).padStart(2, '0')}`
}

export function PresenterView({
  slides,
  images,
  startAt,
  onExit,
  onUseSlideShow,
}: {
  slides: RenderSlide[]
  images: Map<string, HTMLImageElement>

  startAt: number

  onExit: (lastIndex: number) => void

  onUseSlideShow?: (lastIndex: number) => void
}) {
  const { t } = useI18n()

  const order = useMemo(() => {
    const o = slides.map((_, i) => i).filter((i) => !slides[i]!.hidden || i === startAt)
    return o.length > 0 ? o : [startAt]
  }, [slides, startAt])
  const [pos, setPos] = useState(() => Math.max(0, order.indexOf(startAt)))
  const [ended, setEnded] = useState(false)

  const showKeysRef = useRef<ShowKeyState>(INITIAL_SHOW_KEYS)
  const [blank, setBlank] = useState<ShowScreen>('none')
  const setKeys = useCallback((k: ShowKeyState) => {
    showKeysRef.current = k
    setBlank(k.screen)
  }, [])
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight })

  const [allAnims, setAllAnims] = useState<AnimationItem[][] | null>(null)
  const [allNotes, setAllNotes] = useState<string[]>([])

  const navModeRef = useRef<'fresh' | 'all'>('fresh')

  const [hasAudience, setHasAudience] = useState(false)

  const [elapsed, setElapsed] = useState(0)
  const [paused, setPaused] = useState(false)
  const [clock, setClock] = useState(fmtWallClock)
  useEffect(() => {
    if (paused) return
    const t = window.setInterval(() => setElapsed((s) => s + 1), 1000)
    return () => window.clearInterval(t)
  }, [paused])
  useEffect(() => {
    const t = window.setInterval(() => setClock(fmtWallClock()), 10_000)
    return () => window.clearInterval(t)
  }, [])

  const [noteSize, setNoteSize] = useState(15)
  const [minutes, setMinutes] = useState('')
  const plan = useMemo(() => speakingPlan(order.map(index => ({ slideId: String(index + 1), notes: allNotes[index] ?? '' })), Number(minutes) || null),
    [order, allNotes, minutes])

  const [tool, setTool] = useState<'none' | 'pen' | 'laser'>('none')
  const [strokes, setStrokes] = useState<InkStroke[]>([])
  const [laser, setLaser] = useState<{ x: number; y: number } | null>(null)
  const stageboxRef = useRef<HTMLDivElement>(null)
  const drawingRef = useRef(false)
  const laserSentAtRef = useRef(0)

  useEffect(() => {
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getAnimations(i))).then((lists) => {
      if (!cancelled) setAllAnims(lists)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getNotes(i))).then((notes) => {
      if (!cancelled) setAllNotes(notes)
    })
    return () => {
      cancelled = true
    }
  }, [slides])

  const slide = slides[order[pos]!]
  const player = useAnimPlayer(slide?.heightPx ?? 540, slide?.widthPx ?? 960)

  const loadedRef = useRef<{ idx: number; fresh: boolean }>({ idx: order[pos]!, fresh: true })
  useEffect(() => {
    loadedRef.current = { idx: order[pos]!, fresh: navModeRef.current === 'fresh' }
    player.load(allAnims?.[order[pos]!] ?? [], navModeRef.current)
  }, [allAnims, pos, order, player.load]) // eslint-disable-line react-hooks/exhaustive-deps


  useEffect(() => {
    let disposed = false
    void window.slidesApi.presenterStart().then((r) => {
      if (!disposed) setHasAudience(r.audience)
    })
    return () => {
      disposed = true
      void window.slidesApi.presenterEnd()
    }
  }, [])

  useEffect(() => {
    const state: ShowSyncState = {
      idx: loadedRef.current.idx,
      fresh: loadedRef.current.fresh,
      played: player.played,
      playing: player.playing,
      ended,
      black: blank === 'black',
      white: blank === 'white',
    }
    window.slidesApi.presenterSync(state)
  }, [player.epoch, player.played, player.playing, ended, blank])

  useEffect(() => {
    setStrokes([])
    setLaser(null)
    window.slidesApi.presenterInk({ type: 'clear' })
  }, [pos])

  const exitRef = useRef(() => {})
  exitRef.current = () => onExit(order[Math.min(pos, order.length - 1)] ?? startAt)

  const keepFsRef = useRef(false)

  const [covered, setCovered] = useState(false)
  useEffect(() => {

    let alive = true
    const snapped = window.slidesApi.setShowFullScreen?.(true) ?? Promise.resolve()
    void snapped
      .catch(() => {})
      .then(() => {
        if (!IS_MAC) void document.documentElement.requestFullscreen?.().catch(() => {})

        const deadline = performance.now() + 500
        const reveal = () => {
          if (!alive) return
          const w = window.innerWidth
          const h = window.innerHeight
          const settled = w >= screen.width && h >= screen.height
          if (!settled && performance.now() < deadline) {
            requestAnimationFrame(reveal)
            return
          }
          setSize({ w, h })
          setCovered(true)
        }
        requestAnimationFrame(reveal)
      })
    return () => {
      alive = false
      if (!keepFsRef.current) {
        if (document.fullscreenElement) void document.exitFullscreen().catch(() => {})
        void window.slidesApi.setShowFullScreen?.(false)
      }
      liftShowCurtain()
    }
  }, [])

  useEffect(() => {
    if (covered) liftShowCurtain()
  }, [covered])

  useEffect(() => {
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight })
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  const goTo = useCallback((nextPos: number, fresh: boolean) => {
    navModeRef.current = fresh ? 'fresh' : 'all'
    setPos(nextPos)
  }, [])

  const next = useCallback(() => {
    if (ended) {
      exitRef.current()
      return
    }

    if (player.advance()) return
    if (pos >= order.length - 1) setEnded(true)
    else goTo(pos + 1, true)
  }, [ended, pos, order.length, goTo, player.advance]) // eslint-disable-line react-hooks/exhaustive-deps

  const prev = useCallback(() => {
    if (ended) {
      setEnded(false)
      return
    }
    if (pos > 0) goTo(pos - 1, false)
  }, [ended, pos, goTo])

  const nextRef = useRef(next)
  nextRef.current = next
  const prevRef = useRef(prev)
  prevRef.current = prev
  useEffect(
    () =>
      window.slidesApi.onAudienceNav((action) => {
        const r = reduceAudienceNav(showKeysRef.current, action)
        setKeys(r.state)
        if (r.action.type === 'next') nextRef.current()
        else if (r.action.type === 'prev') prevRef.current()
        else if (r.action.type === 'exit') exitRef.current()
      }),
    [setKeys],
  )

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.target instanceof HTMLElement && e.target.closest('input, textarea, select, [contenteditable=true]')) return
      const r = reduceShowKey(showKeysRef.current, e.key)
      if (!r) return
      e.preventDefault()
      setKeys(ended ? { ...r.state, screen: 'none' } : r.state)
      switch (r.action.type) {
        case 'exit':
          exitRef.current()
          return
        case 'next':
          next()
          return
        case 'prev':
          prev()
          return
        case 'first':
          setEnded(false)
          goTo(0, false)
          return
        case 'last':
          setEnded(false)
          goTo(order.length - 1, false)
          return
        case 'goto': {
          const p = gotoPosition(r.action.slideNumber, order)
          if (p == null) return
          setEnded(false)
          goTo(p, false)
          return
        }
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [next, prev, goTo, order, ended, setKeys])

  const filmRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    filmRef.current
      ?.querySelector('.pv-film-cur')
      ?.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'smooth' })
  }, [pos])

  const clearInk = useCallback(() => {
    setStrokes([])
    setLaser(null)
    window.slidesApi.presenterInk({ type: 'clear' })
  }, [])

  const normPoint = useCallback((e: React.PointerEvent): { x: number; y: number } | null => {
    const r = stageboxRef.current?.getBoundingClientRect()
    if (!r || r.width === 0 || r.height === 0) return null
    return {
      x: Math.min(1, Math.max(0, (e.clientX - r.left) / r.width)),
      y: Math.min(1, Math.max(0, (e.clientY - r.top) / r.height)),
    }
  }, [])

  const onStagePointerDown = useCallback(
    (e: React.PointerEvent) => {
      if (tool !== 'pen') return
      const p = normPoint(e)
      if (!p) return
      e.currentTarget.setPointerCapture(e.pointerId)
      drawingRef.current = true
      setStrokes((ss) => [...ss, { color: PEN_COLOR, points: [p.x, p.y] }])
      window.slidesApi.presenterInk({ type: 'stroke-start', x: p.x, y: p.y, color: PEN_COLOR })
    },
    [tool, normPoint],
  )

  const onStagePointerMove = useCallback(
    (e: React.PointerEvent) => {
      if (tool === 'pen' && drawingRef.current) {
        const p = normPoint(e)
        if (!p) return
        setStrokes((ss) => {
          const last = ss[ss.length - 1]
          if (!last) return ss
          return [...ss.slice(0, -1), { ...last, points: [...last.points, p.x, p.y] }]
        })
        window.slidesApi.presenterInk({ type: 'stroke-move', x: p.x, y: p.y })
      } else if (tool === 'laser') {
        const p = normPoint(e)
        if (!p) return
        setLaser(p)
        const now = performance.now()
        if (now - laserSentAtRef.current > 30) {
          laserSentAtRef.current = now
          window.slidesApi.presenterInk({ type: 'laser', x: p.x, y: p.y })
        }
      }
    },
    [tool, normPoint],
  )

  const onStagePointerUp = useCallback(() => {
    drawingRef.current = false
  }, [])

  const onStagePointerLeave = useCallback(() => {
    if (tool === 'laser') {
      setLaser(null)
      window.slidesApi.presenterInk({ type: 'laser', x: -1, y: -1 })
    }
  }, [tool])

  if (!slide) return null

  const ar = slide.widthPx / slide.heightPx
  const mainW = size.w - SIDE_W
  const mainH = size.h - TOP_H - TIMER_H - BOTTOM_H - FILM_H
  const fitW = Math.max(80, Math.round(Math.min(mainW - 48, (mainH - 16) * ar)))
  const fitH = Math.round(fitW / ar)

  const nextSlide = ended ? null : (slides[order[pos + 1] ?? -1] ?? null)
  const notes = allNotes[order[pos]!] ?? ''

  const useShow = () => {
    keepFsRef.current = true
    onUseSlideShow?.(order[Math.min(pos, order.length - 1)] ?? startAt)
  }

  return (
    <div className={`presenter${covered ? '' : ' pv-uncovered'}`}>
      <div className="pv-top">
        <button
          className="pv-top-btn pv-top-exit"
          onClick={() => exitRef.current()}
          data-tip={t('panePresenterEndTip')}
        >
          <V2Icon name="close" size={14} /> {t('panePresenterEndShow')}
        </button>
        <button
          className="pv-top-btn"
          disabled={!hasAudience}
          onClick={() => void window.slidesApi.presenterSwap()}
          data-tip={hasAudience ? t('panePresenterSwapTip') : t('panePresenterNoSecond')}
        >
          <V2Icon name="switch-row-column" size={14} /> {t('panePresenterSwap')}
        </button>
        {onUseSlideShow && (
          <button className="pv-top-btn" onClick={useShow} data-tip={t('panePresenterUseShowTip')}>
            <V2Icon name="play" size={14} /> {t('panePresenterUseShow')}
          </button>
        )}
        <div className="pv-top-spacer" />
        {!hasAudience && <span className="pv-top-hint">{t('panePresenterSingleHint')}</span>}
      </div>
      <div className="pv-body">
        <div className="pv-left">
          <div className="pv-timer-row">
            <span className="pv-timer" data-tip={t('panePresenterElapsed')}>
              {fmtElapsed(elapsed)}
            </span>
            <button
              className="pv-mini-btn"
              onClick={() => setPaused((v) => !v)}
              data-tip={paused ? t('panePresenterResume') : t('panePresenterPause')}
              aria-label={paused ? t('panePresenterResume') : t('panePresenterPause')}
            >
              <V2Icon name={paused ? 'play' : 'pause'} size={16} />
            </button>
            <button
              className="pv-mini-btn"
              onClick={() => {
                setElapsed(0)
                setPaused(false)
              }}
              data-tip={t('panePresenterRestart')}
              aria-label={t('panePresenterRestart')}
            >
              <V2Icon name="refresh" size={15} />
            </button>
            <div className="pv-top-spacer" />
            <span className="pv-clock" data-tip={t('panePresenterClock')}>
              {clock}
            </span>
          </div>
          <div
            className="pv-stage"
            onClick={
              tool === 'none'
                ? () => (blank === 'none' ? next() : setKeys(INITIAL_SHOW_KEYS))
                : undefined
            }
          >
            {ended ? (
              <div className="pv-end">{t('panePresenterEnded')}</div>
            ) : (
              <div
                ref={stageboxRef}
                className={`pv-stagebox${tool !== 'none' ? ` pv-tool-${tool}` : ''}`}
                style={{ width: fitW, height: fitH }}
                onPointerDown={onStagePointerDown}
                onPointerMove={onStagePointerMove}
                onPointerUp={onStagePointerUp}
                onPointerLeave={onStagePointerLeave}
              >
                <AnimatedSlideStage
                  slide={slide}
                  images={images}
                  width={fitW}
                  states={player.states}
                />
                <ShowMediaLayer
                  key={order[pos]!}
                  slide={slide}
                  slideIndex={order[pos]!}
                  width={fitW}
                  commands={player.mediaCmds}
                  epoch={player.epoch}
                  mediaBase={player.mediaBase}
                  muted
                  interactive={false}
                />
                <InkLayer strokes={strokes} laser={laser} width={fitW} height={fitH} />
                {blank !== 'none' && (
                  <div
                    className={blank === 'black' ? 'pv-black' : 'pv-white'}
                    data-tip={t(
                      blank === 'black' ? 'panePresenterBlackOn' : 'panePresenterWhiteOn',
                    )}
                  />
                )}
              </div>
            )}
          </div>
          <div className="pv-bottomrow">
            <div className="pv-tools">
              <button
                className={`pv-tool-btn${tool === 'pen' ? ' pv-tool-on' : ''}`}
                onClick={() => setTool((cur) => (cur === 'pen' ? 'none' : 'pen'))}
                data-tip={t('panePresenterPen')}
                aria-label={t('panePresenterPen')}
              >
                <V2Icon name="pencil" size={16} />
              </button>
              <button
                className={`pv-tool-btn${tool === 'laser' ? ' pv-tool-on' : ''}`}
                onClick={() => setTool((cur) => (cur === 'laser' ? 'none' : 'laser'))}
                data-tip={t('panePresenterLaser')}
                aria-label={t('panePresenterLaser')}
              >
                ◉
              </button>
              <button
                className="pv-tool-btn"
                disabled={strokes.length === 0}
                onClick={clearInk}
                data-tip={t('panePresenterEraseInk')}
                aria-label={t('panePresenterEraseInk')}
              >
                <V2Icon name="eraser" size={16} />
              </button>
              <button
                className={`pv-tool-btn${blank === 'black' ? ' pv-tool-on' : ''}`}
                onClick={() => setKeys(toggleScreen(showKeysRef.current, 'black'))}
                data-tip={t('panePresenterBlackTip')}
                aria-label={t('panePresenterBlackTip')}
              >
                ▮
              </button>
            </div>
            <div className="pv-nav">
              <button
                className="pv-round"
                disabled={!ended && pos === 0}
                onClick={prev}
                data-tip={t('panePresenterPrevTip')}
                aria-label={t('panePresenterPrevTip')}
              >
                <V2Icon name="chevron-left" size={16} />
              </button>
              <div className="pv-nav-mid">
                <div className="pv-nav-label">
                  {t('panePresenterSlideOf', { cur: pos + 1, total: order.length })}
                </div>
                <div className="pv-progress">
                  <div style={{ width: `${Math.round(((pos + 1) / order.length) * 100)}%` }} />
                </div>
              </div>
              <button
                className="pv-round"
                onClick={next}
                data-tip={t('panePresenterNextTip')}
                aria-label={t('panePresenterNextTip')}
              >
                <V2Icon name="chevron-right" size={16} />
              </button>
            </div>
            <div className="pv-tools" style={{ visibility: 'hidden' }} aria-hidden />
          </div>
        </div>
        <div className="pv-side">
          <div className="pv-section-label">{t('panePresenterNextSlide')}</div>
          <div className="pv-next">
            {nextSlide ? (
              <SlideThumb slide={nextSlide} images={images} width={SIDE_W - 28} />
            ) : (
              <div className="pv-next-none">{ended ? '—' : t('panePresenterLastSlide')}</div>
            )}
          </div>
          <div className="pv-section-label">{t('panePresenterNotes')}</div>
          <details className="pv-speaking-plan">
            <summary>{t('appSpeakingTotal', { time: formatClock(plan.seconds * 1000) })}</summary>
            <div>{t('appSpeakingRate')}</div>
            {plan.missing > 0 && <div>{t('appSpeakingMissing', { count: plan.missing })}</div>}
            <label>{t('appSpeakingTarget')} <input type="number" min="1" step="1" value={minutes}
              onChange={event => setMinutes(event.target.value)} /></label>
            {plan.over > 0 && <div>{t('appSpeakingOver', { time: formatClock(plan.over * 1000), n: plan.longest ?? '' })}</div>}
          </details>
          <div className="pv-notes" style={{ fontSize: noteSize }}>
            {notes.trim() ? notes : t('panePresenterNoNotes')}
          </div>
          <div className="pv-notes-size">
            <button
              className="pv-mini-btn"
              onClick={() => setNoteSize((s) => Math.min(28, s + 2))}
              data-tip={t('panePresenterNotesBigger')}
            >
              A⁺
            </button>
            <button
              className="pv-mini-btn"
              onClick={() => setNoteSize((s) => Math.max(11, s - 2))}
              data-tip={t('panePresenterNotesSmaller')}
            >
              A⁻
            </button>
          </div>
        </div>
      </div>
      <div className="pv-film" ref={filmRef}>
        {order.map((idx, i) => (
          <div
            key={idx}
            className={`pv-film-item${i === pos ? ' pv-film-cur' : ''}`}
            onClick={() => {
              setEnded(false)
              goTo(i, false)
            }}
            data-tip={t('panePresenterFilmSlideN', { n: i + 1 })}
          >
            <SlideThumb slide={slides[idx]!} images={images} width={150} />
          </div>
        ))}
      </div>
    </div>
  )
}
