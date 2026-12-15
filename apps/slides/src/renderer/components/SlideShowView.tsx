import { V2Icon } from '@neuprose/ui'
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { RenderNode, RenderSlide, ShapeRenderNode } from '@neuprose/pptx-render'
import type {
  AnimationItem,
  LinkTargetOp,
  ShapeKey,
  ShowTiming,
  TransitionKind,
} from '../../shared/ipc'
import { RecordingBar } from '../narration/RecordingBar'
import { useNarrationRecording, type NarrationTake } from '../narration/use-recording'
import { AnimatedSlideStage, useAnimPlayer } from './AnimatedSlide'
import { ShowMediaLayer } from './ShowMediaLayer'
import { useI18n } from '../i18n/locale'
import { MorphStage } from './MorphStage'
import { ContextMenu } from './ContextMenu'
import { SlideThumb } from '../SlideThumb'
import {
  gotoPosition,
  INITIAL_SHOW_KEYS,
  pushVisited,
  reduceShowKey,
  toggleScreen,
  type ShowKeyState,
  type ShowScreen,
} from '../show-keys'
import { buildShowMenu } from '../show-menu'
import {
  computePlayOrder,
  finishRehearse,
  formatClock,
  startRehearse,
  switchRehearsePage,
  type RehearseTiming,
} from '../slideshow-utils'
import { liftShowCurtain } from '../show-actions'

const ANIMATED = [
  'fade',
  'push',
  'wipe',
  'split',
  'circle',
  'cover',
  'pull',
  'dissolve',
  'zoom',
] as const

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const GRID_THUMB_W = 200

export function SlideShowView({
  slides,
  images,
  startAt,
  onExit,
  customOrder,
  rehearseMode,
  onRehearseDone,
  recordMode,
  onRecordDone,
}: {
  slides: RenderSlide[]
  images: Map<string, HTMLImageElement>

  startAt: number

  onExit: (lastIndex: number) => void

  customOrder?: number[]

  rehearseMode?: boolean

  onRehearseDone?: (perPageSec: number[]) => void

  recordMode?: boolean

  onRecordDone?: (take: Promise<NarrationTake | null>) => void
}) {
  const { t } = useI18n()

  const order = useMemo(
    () => computePlayOrder(slides, startAt, customOrder),
    [slides, startAt, customOrder],
  )
  const [pos, setPos] = useState(() => Math.max(0, order.indexOf(startAt)))
  const [ended, setEnded] = useState(false)

  const [anim, setAnim] = useState<{ kind: TransitionKind; nonce: number }>({
    kind: 'none',
    nonce: 0,
  })
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight })

  const [covered, setCovered] = useState(false)

  const transRef = useRef<TransitionKind[]>([])

  const [timings, setTimings] = useState<ShowTiming[] | null>(null)

  const [allAnims, setAllAnims] = useState<AnimationItem[][] | null>(null)

  const keysRef = useRef<ShapeKey[][]>([])

  const linksRef = useRef<Array<Map<string, LinkTargetOp>>>([])

  const runLinksRef = useRef<Array<Map<string, LinkTargetOp>>>([])

  const [morph, setMorph] = useState<{ fromIdx: number; toIdx: number; nonce: number } | null>(null)

  const navModeRef = useRef<'fresh' | 'all'>('fresh')

  const showKeysRef = useRef<ShowKeyState>(INITIAL_SHOW_KEYS)
  const [blank, setBlank] = useState<ShowScreen>('none')
  const setKeys = useCallback((k: ShowKeyState) => {
    showKeysRef.current = k
    setBlank(k.screen)
  }, [])
  const [menu, setMenu] = useState<{ x: number; y: number } | null>(null)
  const menuRef = useRef(menu)
  menuRef.current = menu
  const [grid, setGrid] = useState(false)
  const gridRef = useRef(grid)
  gridRef.current = grid

  const showRef = useRef<HTMLDivElement>(null)
  const menuClickRef = useRef(false)
  useEffect(() => {
    const onPress = (event: PointerEvent) => {
      const target = event.target
      menuClickRef.current = menuRef.current !== null && event.button === 0 &&
        target instanceof Element && !!showRef.current?.contains(target) &&
        !target.closest('.ctx-menu')
    }
    const clearPress = () => { menuClickRef.current = false }
    // Register before the context menu opens so its outside-press listener can close it safely.
    window.addEventListener('pointerdown', onPress, true)
    window.addEventListener('pointercancel', clearPress, true)
    return () => {
      window.removeEventListener('pointerdown', onPress, true)
      window.removeEventListener('pointercancel', clearPress, true)
    }
  }, [])

  useEffect(() => {
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getTransition(i))).then((kinds) => {
      if (!cancelled) transRef.current = kinds
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getShowTiming(i))).then((list) => {
      if (!cancelled) setTimings(list)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getAnimations(i))).then((lists) => {
      if (!cancelled) setAllAnims(lists)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getShapeKeys(i))).then((keys) => {
      if (!cancelled) keysRef.current = keys
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getSlideLinks(i))).then((lists) => {
      if (!cancelled)
        linksRef.current = lists.map(
          (list) => new Map(list.map(({ sourceId, target }) => [sourceId, target])),
        )
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getRunLinks(i))).then((lists) => {
      if (!cancelled)
        runLinksRef.current = lists.map(
          (list) =>
            new Map(
              list.map((l) => [`${l.sourceId}:${l.paraIndex}:${l.runIndex}`, l.target] as const),
            ),
        )
    })
    return () => {
      cancelled = true
    }
  }, [slides])

  const slide = slides[order[pos]!]
  const player = useAnimPlayer(slide?.heightPx ?? 540, slide?.widthPx ?? 960)

  const narrationIds = useMemo(
    () => new Set(timings?.[order[pos]!]?.narrationIds ?? []),
    [timings, order, pos],
  )
  const shownSlide = useMemo(
    () =>
      slide && narrationIds.size > 0
        ? { ...slide, nodes: slide.nodes.filter((n) => !narrationIds.has(n.sourceId)) }
        : slide,
    [slide, narrationIds],
  )

  const rehearseRef = useRef<RehearseTiming | null>(null)
  const [, setRehearseTick] = useState(0)
  useEffect(() => {
    if (!rehearseMode) return
    rehearseRef.current = startRehearse(slides.length, order[pos] ?? startAt, Date.now())
    const h = window.setInterval(() => setRehearseTick((n) => n + 1), 500)
    return () => window.clearInterval(h)

  }, [rehearseMode]) // eslint-disable-line react-hooks/exhaustive-deps
  const curIdx = order[pos]
  useEffect(() => {
    const t = rehearseRef.current
    if (t && curIdx != null && curIdx !== t.currentIndex) {
      rehearseRef.current = switchRehearsePage(t, curIdx, Date.now())
    }
  }, [curIdx])

  useEffect(() => {
    player.load(allAnims?.[order[pos]!] ?? [], navModeRef.current)
  }, [allAnims, pos, order, player.load]) // eslint-disable-line react-hooks/exhaustive-deps

  const recording = useNarrationRecording(!!recordMode, curIdx, ended)

  const exitRef = useRef(() => {})
  exitRef.current = () => {
    if (recordMode && onRecordDone) onRecordDone(recording.finish())

    const t = rehearseRef.current
    if (rehearseMode && onRehearseDone && t) {
      rehearseRef.current = null
      onRehearseDone(finishRehearse(t, Date.now()))
    }
    onExit(order[Math.min(pos, order.length - 1)] ?? startAt)
  }

  useEffect(() => {

    let entered = !!document.fullscreenElement
    let exitTimer = 0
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
    const onFsChange = () => {
      if (document.fullscreenElement) {
        entered = true
        window.clearTimeout(exitTimer)
        return
      }
      if (!entered) return

      window.clearTimeout(exitTimer)
      exitTimer = window.setTimeout(() => {
        if (!document.fullscreenElement) exitRef.current()
      }, 150)
    }
    document.addEventListener('fullscreenchange', onFsChange)
    return () => {
      alive = false
      window.clearTimeout(exitTimer)
      document.removeEventListener('fullscreenchange', onFsChange)
      if (document.fullscreenElement) void document.exitFullscreen().catch(() => {})
      void window.slidesApi.setShowFullScreen?.(false)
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

  const visitedRef = useRef<number[]>([])
  const goTo = useCallback(
    (nextPos: number, animate: boolean, fromHistory = false) => {
      const target = order[nextPos]
      if (target == null) return
      if (nextPos !== pos && !fromHistory) visitedRef.current = pushVisited(visitedRef.current, pos)
      navModeRef.current = animate ? 'fresh' : 'all'
      const current = order[pos]
      let kind: TransitionKind = 'none'
      if (animate) {
        kind = transRef.current[target] ?? 'none'
        if (kind === 'random') kind = ANIMATED[Math.floor(Math.random() * ANIMATED.length)]!
      }
      if (kind === 'morph' && current != null && current !== target) {

        setMorph((m) => ({ fromIdx: current, toIdx: target, nonce: (m?.nonce ?? 0) + 1 }))
        setAnim((a) => ({ kind: 'none', nonce: a.nonce + 1 }))
      } else {

        if (kind === 'morph') kind = 'fade'
        setMorph(null)
        setAnim((a) => ({ kind, nonce: a.nonce + 1 }))
      }
      setPos(nextPos)
    },
    [order, pos],
  )

  const lastViewed = useCallback(() => {
    const p = visitedRef.current.pop()
    if (p == null) return
    setEnded(false)
    goTo(p, false, true)
  }, [goTo])

  const next = useCallback(() => {
    if (ended) {
      exitRef.current()
      return
    }

    if (player.advance()) return
    if (pos >= order.length - 1) setEnded(true)
    else goTo(pos + 1, true)
  }, [ended, pos, order.length, goTo, player.advance]) // eslint-disable-line react-hooks/exhaustive-deps




  const advanceMs = curIdx == null ? null : (timings?.[curIdx]?.advanceMs ?? null)
  const turnPage = useCallback(() => {
    if (ended) return
    if (pos >= order.length - 1) setEnded(true)
    else goTo(pos + 1, true)
  }, [ended, pos, order.length, goTo])
  const turnPageRef = useRef(turnPage)
  turnPageRef.current = turnPage
  useEffect(() => {
    if (recordMode || rehearseMode || ended || advanceMs == null) return
    const timer = window.setTimeout(() => turnPageRef.current(), advanceMs)
    return () => window.clearTimeout(timer)
  }, [pos, advanceMs, ended, recordMode, rehearseMode])

  const prev = useCallback(() => {
    if (ended) {
      setEnded(false)
      return
    }
    if (pos > 0) goTo(pos - 1, false)
  }, [ended, pos, goTo])

  const followLink = useCallback(
    (target: LinkTargetOp) => {
      if (target.kind === 'slide') {
        const p = order.indexOf(target.slideIndex)

        if (p >= 0) {
          setEnded(false)
          goTo(p, true)
        }
        return
      }
      if (target.kind === 'action') {
        const jump = (p: number | null) => {
          if (p == null || p < 0 || p >= order.length) return
          setEnded(false)
          goTo(p, true)
        }

        switch (target.action) {
          case 'nextslide':
            jump(pos + 1)
            return
          case 'previousslide':
            jump(pos - 1)
            return
          case 'firstslide':
            jump(0)
            return
          case 'lastslide':
            jump(order.length - 1)
            return
          case 'lastslideviewed':
            lastViewed()
            return
          case 'endshow':
            exitRef.current()
            return
        }
      }

      window.open(target.url, '_blank', 'noreferrer')
    },
    [order, goTo, pos, lastViewed],
  )

  const linkAt = useCallback(
    (e: React.MouseEvent<HTMLElement>): LinkTargetOp | null => {
      const cur = order[pos]
      const links = (cur != null ? linksRef.current[cur] : undefined) ?? new Map()
      const runLinks = (cur != null ? runLinksRef.current[cur] : undefined) ?? new Map()
      if ((!links.size && !runLinks.size) || !slide) return null
      const rect = e.currentTarget.getBoundingClientRect()
      const kx = slide.widthPx / rect.width
      return hitLink(
        slide.nodes,
        (e.clientX - rect.left) * kx,
        (e.clientY - rect.top) * kx,
        links,
        runLinks,
      )
    },
    [order, pos, slide],
  )

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (menuRef.current) return
      if (gridRef.current) {
        if (e.key === 'Escape') {
          e.preventDefault()
          setGrid(false)
        }
        return
      }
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

  const onRootClick = (e: React.MouseEvent) => {
    if ((e.target as Element).closest('.ctx-menu, .ss-grid')) return
    if (showKeysRef.current.screen !== 'none') {
      setKeys(INITIAL_SHOW_KEYS)
      return
    }
    next()
  }

  if (!slide) return null
  const fitW = Math.round(Math.min(size.w, (size.h * slide.widthPx) / slide.heightPx))

  const rehearse = rehearseRef.current
  const sinceEntered = rehearse ? Date.now() - rehearse.enteredAt : 0
  const rehearseCurMs = rehearse
    ? (rehearse.perPageMs[rehearse.currentIndex] ?? 0) + sinceEntered
    : 0
  const rehearseTotalMs = rehearse
    ? rehearse.perPageMs.reduce((a, b) => a + b, 0) + sinceEntered
    : 0

  const menuItems = menu
    ? buildShowMenu(
        t,
        {
          pos,
          count: order.length,
          ended,
          pending: player.pending,
          hasLastViewed: visitedRef.current.length > 0,
          screen: blank,
        },
        {
          next,
          prev,
          lastViewed,
          seeAll: () => setGrid(true),
          setScreen: (sc) => {
            if (!ended) setKeys(toggleScreen(showKeysRef.current, sc))
          },
          end: () => exitRef.current(),
        },
      )
    : null

  return (
    <div
      ref={showRef}
      className="slideshow"
      onClick={onRootClick}
      onClickCapture={(e) => {
        if (!menuClickRef.current) return
        menuClickRef.current = false
        e.stopPropagation()
      }}
      onContextMenu={(e) => {
        e.preventDefault()
        if (!covered || grid) return
        setMenu({ x: e.clientX, y: e.clientY })
      }}
    >
      {!covered ? null : ended ? (
        <div className="ss-end">{t('paneShowEndedClick')}</div>
      ) : (
        <>
          {morph && slides[morph.fromIdx] && slides[morph.toIdx] ? (
            <div key={`morph-${morph.nonce}`} className="ss-frame">
              <MorphStage
                from={slides[morph.fromIdx]!}
                to={slides[morph.toIdx]!}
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
              <div
                style={{ position: 'relative', width: fitW, margin: '0 auto' }}
                onClick={(e) => {
                  const target = linkAt(e)
                  if (!target) return
                  e.stopPropagation()
                  followLink(target)
                }}
                onMouseMove={(e) => {
                  e.currentTarget.style.cursor = linkAt(e) ? 'pointer' : ''
                }}
              >
                <AnimatedSlideStage
                  slide={shownSlide!}
                  images={images}
                  width={fitW}
                  states={player.states}
                />
                <ShowMediaLayer
                  key={order[pos]!}
                  slide={recordMode ? shownSlide! : slide}
                  hiddenIds={narrationIds}
                  slideIndex={order[pos]!}
                  width={fitW}
                  commands={player.mediaCmds}
                  epoch={player.epoch}
                  mediaBase={player.mediaBase}
                />
              </div>
            </div>
          )}
          {recordMode && (
            <RecordingBar
              phase={recording.phase}
              slideElapsedMs={recording.slideElapsedMs}
              elapsedMs={recording.elapsedMs}
              onTogglePause={recording.togglePause}
            />
          )}
          {rehearseMode && rehearse && (
            <div className="ss-rehearse" data-tip={t('paneShowRehearseTip')}>
              <span className="ss-rehearse-cur">
                <V2Icon name="timer" size={14} /> {formatClock(rehearseCurMs)}
              </span>
              <span className="ss-rehearse-total">
                {t('paneShowRehearseTotal', { time: formatClock(rehearseTotalMs) })}
              </span>
            </div>
          )}
          <div className="ss-counter">
            {pos + 1} / {order.length}
          </div>
          {blank !== 'none' && <div className={blank === 'black' ? 'ss-black' : 'ss-white'} />}
        </>
      )}
      {grid && (
        <div
          className="ss-grid"
          onClick={(e) => {
            e.stopPropagation()
            setGrid(false)
          }}
        >
          {order.map((idx, p) => (
            <button
              key={idx}
              className={`ss-grid-item${p === pos ? ' ss-grid-cur' : ''}`}
              onClick={(e) => {
                e.stopPropagation()
                setGrid(false)
                setEnded(false)
                goTo(p, false)
              }}
            >
              <SlideThumb slide={slides[idx]!} images={images} width={GRID_THUMB_W} />
              <span className="ss-grid-num">{idx + 1}</span>
            </button>
          ))}
        </div>
      )}
      {menu && menuItems && (
        <ContextMenu x={menu.x} y={menu.y} items={menuItems} onClose={() => setMenu(null)} />
      )}
    </div>
  )
}

function hitLink(
  nodes: RenderNode[],
  x: number,
  y: number,
  links: Map<string, LinkTargetOp>,
  runLinks: Map<string, LinkTargetOp>,
): LinkTargetOp | null {
  for (let i = nodes.length - 1; i >= 0; i--) {
    const n = nodes[i]!
    const { box } = n
    if (x < box.x || y < box.y || x > box.x + box.w || y > box.y + box.h) continue
    if (n.type === 'group') {
      const inner = hitLink(n.children, x - box.x, y - box.y, links, runLinks)
      if (inner) return inner
    }

    const text = (n as ShapeRenderNode).text
    if (text && runLinks.size) {
      let para = -1
      for (const ln of text.lines) {
        if (ln.paraStart !== false) para++
        const ly = box.y + text.insets.t + ln.top
        if (y < ly || y > ly + ln.height) continue
        for (const r of ln.runs) {
          if (r.srcRunIdx == null) continue
          const rx = box.x + text.insets.l + r.x
          if (x < rx || x > rx + r.widthPx) continue
          const target = runLinks.get(`${n.sourceId}:${para}:${r.srcRunIdx}`)
          if (target) return target
        }
      }
    }
    const target = links.get(n.sourceId)
    if (target) return target
  }
  return null
}
