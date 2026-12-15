import React, { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { CheckCheck, LocateFixed, X } from 'lucide-react'
import { format } from '@neuprose/i18n'
import type { NativeDraftPreview as NativeDraftPreviewData } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { nativeDraftPreviewStrings } from '../i18n/strings-native-draft-preview'
import { NativeDraftSheet } from './NativeDraftSheet'
import './native-draft-preview.css'

type Page = NativeDraftPreviewData['pages'][number]
interface Props {
  preview: NativeDraftPreviewData
  onClose: () => void
}

// The host may send null between revisions. Keep only IDs across that gap,
// never canvases, render trees or decoded images.
const recentDrafts = new Map<string, { seen: Set<string>; manualId: string | null }>()

function checkState(page: Page, revision: number) {
  if (page.status === 'draft') return 'draft'
  if (page.status === 'needs-refinement') return 'refine'
  return page.checkedRevision !== undefined && page.checkedRevision < revision
    ? 'earlier'
    : 'checked'
}

function useViewport() {
  const viewport = useRef<HTMLDivElement>(null)
  const [size, setSize] = useState({ width: 640, height: 360, railWidth: 640, slot: 128 })
  useLayoutEffect(() => {
    const host = viewport.current!
    const workspace = host.parentElement!
    const measure = () => {
      const width = host.clientWidth
      const height = host.clientHeight
      if (!width || !height) return
      // The filmstrip affects the page height, so size it from the outer
      // workspace to avoid a resize feedback loop at slot boundaries.
      const slot = Math.max(
        96,
        Math.min(148, Math.floor(width / 5), Math.floor(workspace.clientHeight / 4)),
      )
      const railWidth = Math.min(workspace.clientWidth, slot * 10)
      setSize((old) =>
        old.width === width &&
        old.height === height &&
        old.slot === slot &&
        old.railWidth === railWidth
          ? old
          : { width, height, railWidth, slot },
      )
    }
    measure()
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(measure)
    observer?.observe(host)
    observer?.observe(workspace)
    if (!observer) window.addEventListener('resize', measure)
    return () => {
      observer?.disconnect()
      window.removeEventListener('resize', measure)
    }
  }, [size.slot]) // Re-measure the new filmstrip height before first paint.
  return { viewport, ...size }
}

export function NativeDraftPreview(props: Props) {
  if (!props.preview.pages.length) return null
  const session = JSON.stringify([props.preview.runId, props.preview.draftId])
  return <DraftWorkbench key={session} session={session} {...props} />
}

function DraftWorkbench({ preview, onClose, session }: Props & { session: string }) {
  const { lang } = useI18n()
  const labels = nativeDraftPreviewStrings[lang]
  const { pages, updatedSlideId, revision } = preview
  const [history] = useState(
    () => recentDrafts.get(session) ?? { seen: new Set<string>(), manualId: null },
  )
  const [manualId, setManualId] = useState<string | null>(history.manualId)
  const manualIndex = manualId === null ? -1 : pages.findIndex((p) => p.slideId === manualId)
  const following = manualIndex < 0
  const requestedIndex = following
    ? pages.findIndex((p) => p.slideId === updatedSlideId)
    : manualIndex
  const index = requestedIndex < 0 ? pages.length - 1 : requestedIndex
  const selected = pages[index]!
  const enter = selected.status === 'draft' && !history.seen.has(selected.slideId)
  const currentPage = format(labels.page, { n: selected.pageIndex + 1 })
  const currentState = checkState(selected, revision)
  const count = pages.filter((page) => checkState(page, revision) === 'checked').length
  const progress = format(labels.progress, { count, total: pages.length })

  useLayoutEffect(() => {
    if (following && manualId !== null) setManualId(null)
    history.manualId = following ? null : manualId
    for (const page of pages) if (page.slide.nodes.length) history.seen.add(page.slideId)
    recentDrafts.delete(session)
    recentDrafts.set(session, history)
    if (recentDrafts.size > 4) recentDrafts.delete(recentDrafts.keys().next().value!)
  }, [following, history, manualId, pages, session])

  const { viewport, width, height, railWidth, slot } = useViewport()
  const aspect = selected.slide.widthPx / selected.slide.heightPx
  const sheetWidth = Math.min(width, 1600, Math.min(height, 1200) * aspect)
  const rail = useRef<HTMLElement>(null)
  const initialFirst = Math.max(0, index - Math.floor(railWidth / slot) + 1)
  const [first, setFirst] = useState(initialFirst)
  const last = first + Math.ceil(railWidth / slot) + 1
  const thumbWidth = slot - 12
  const thumbHeight = Math.round((thumbWidth * 9) / 16)

  // Keep every button accessible, but mount only the visible canvases and
  // one neighbour on each side. Scrolling updates the window once per slot.
  useLayoutEffect(() => {
    const strip = rail.current!
    const button = strip.children[index] as HTMLButtonElement
    const left = button.offsetLeft
    const right = left + button.offsetWidth
    if (left < strip.scrollLeft) strip.scrollLeft = left
    else if (right > strip.scrollLeft + strip.clientWidth)
      strip.scrollLeft = right - strip.clientWidth
    setFirst(strip.clientWidth ? Math.max(0, Math.floor(strip.scrollLeft / slot)) : initialFirst)
    if (strip.contains(document.activeElement)) button.focus({ preventScroll: true })
  }, [index, slot, railWidth, initialFirst])

  useEffect(() => {
    const navigate = (e: KeyboardEvent) => {
      const root = rail.current?.closest('.native-draft-preview')
      if (
        !root ||
        e.defaultPrevented ||
        e.isComposing ||
        e.ctrlKey ||
        e.altKey ||
        e.metaKey ||
        e.shiftKey
      )
        return
      if (
        e.target !== document.body &&
        e.target !== window &&
        !(e.target instanceof Node && root.contains(e.target))
      )
        return
      let next: number
      switch (e.key) {
        case 'ArrowLeft':
        case 'ArrowUp':
        case 'PageUp':
          next = Math.max(0, index - 1)
          break
        case 'ArrowRight':
        case 'ArrowDown':
        case 'PageDown':
          next = Math.min(pages.length - 1, index + 1)
          break
        case 'Home':
          next = 0
          break
        case 'End':
          next = pages.length - 1
          break
        case 'Escape':
          e.preventDefault()
          onClose()
          return
        default:
          return
      }
      e.preventDefault()
      setManualId(pages[next]!.slideId)
      const button = rail.current?.children[next] as HTMLButtonElement | undefined
      button?.focus({ preventScroll: true })
    }
    window.addEventListener('keydown', navigate)
    return () => window.removeEventListener('keydown', navigate)
  }, [index, pages, onClose])

  return (
    <section className="native-draft-preview" aria-label={labels.title}>
      <header className="native-draft-preview__header">
        <div className="native-draft-preview__heading">
          <div className="native-draft-preview__title-row">
            <strong>{labels.title}</strong>
            <span className="native-draft-preview__current" role="status">
              <span className={`native-draft-preview__status-dot is-${currentState}`} aria-hidden="true" />
              {currentPage} · {labels[currentState]}
            </span>
            <span
              className="native-draft-preview__counter as-tabular"
              title={progress}
              aria-label={progress}
              role="status"
            >
              <span className="native-draft-preview__meter" aria-hidden="true">
                <span style={{ transform: `scaleX(${count / pages.length})` }} />
              </span>
              <CheckCheck size={15} aria-hidden="true" />
              {count} / {pages.length}
            </span>
          </div>
        </div>
        <button
          type="button"
          className="native-draft-preview__follow"
          aria-pressed={following}
          aria-label={labels.follow}
          title={labels.follow}
          onClick={() => setManualId(following ? selected.slideId : null)}
        >
          <LocateFixed size={15} aria-hidden="true" />
          <span>{labels.follow}</span>
        </button>
        <button
          type="button"
          className="native-draft-preview__close"
          title={labels.close}
          aria-label={labels.close}
          onClick={onClose}
        >
          <X size={17} aria-hidden="true" />
        </button>
      </header>
      <div className="native-draft-preview__page" ref={viewport}>
        <div
          className="native-draft-preview__sheet"
          key={selected.slideId}
          role="img"
          aria-label={currentPage}
        >
          <NativeDraftSheet
            slide={selected.slide}
            width={sheetWidth}
            motion={following ? (enter ? 'enter' : 'follow') : undefined}
          />
        </div>
      </div>
      <nav
        className="native-draft-preview__pages"
        aria-label={labels.pages}
        ref={rail}
        style={{ maxWidth: railWidth }}
        onScroll={(e) => setFirst(Math.max(0, Math.floor(e.currentTarget.scrollLeft / slot)))}
      >
        {pages.map((page, i) => {
          const state = checkState(page, revision)
          const stateClass = state === 'earlier' ? 'is-checked is-earlier' : `is-${state}`
          const number = page.pageIndex + 1
          const pageLabel = format(labels.page, { n: number })
          const caption = `${pageLabel} · ${labels[state]}`
          const visible = i >= first - 1 && i <= last
          return (
            <button
              type="button"
              key={page.slideId}
              className={`native-draft-preview__pill ${stateClass}`}
              aria-pressed={i === index}
              aria-label={caption}
              title={caption}
              tabIndex={i === index ? 0 : -1}
              style={{ width: slot }}
              onClick={() => setManualId(page.slideId)}
            >
              <span
                className="native-draft-preview__thumbnail"
                style={{ height: thumbHeight }}
                aria-hidden="true"
              >
                {visible && (
                  <NativeDraftSheet
                    slide={page.slide}
                    width={Math.min(
                      thumbWidth,
                      (thumbHeight * page.slide.widthPx) / page.slide.heightPx,
                    )}
                  />
                )}
              </span>
              <span className="native-draft-preview__caption">
                <span className="native-draft-preview__page-num as-tabular">
                  <span className="native-draft-preview__sr">{pageLabel}</span>
                  {String(number).padStart(2, '0')}
                </span>
                <span
                  className={`native-draft-preview__status-dot ${stateClass}`}
                  aria-hidden="true"
                />
                <span className="native-draft-preview__page-state">{labels[state]}</span>
              </span>
            </button>
          )
        })}
      </nav>
    </section>
  )
}
