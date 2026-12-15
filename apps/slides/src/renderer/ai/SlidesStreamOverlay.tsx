import React, { useEffect, useRef, useState } from 'react'
import {
  extractAllStreamingJsonStrings,
  extractStreamingJsonInt,
  extractStreamingJsonString,
  type AgentToolArgumentProjection,
} from '@neuprose/ui'
import { useI18n, type StringKey } from '../i18n/locale'
import { activeSlidesStream, normalizeToolName, TOOL_PRESENTATION } from './deck-progress-view'

export { mergeStreamsIntoProgressSnapshot } from './deck-progress-view'

export interface SlidesStreamPreviewState {
  readonly callId: string
  readonly toolName: string
  readonly labelKey: StringKey
  readonly items: readonly string[]
  readonly closed: boolean
  readonly detailKey?: StringKey
  readonly suffix: string
  readonly slideIndex?: number
}

function samePreview(a: SlidesStreamPreviewState | null, b: SlidesStreamPreviewState | null): boolean {
  if (a === b) return true
  if (!a || !b) return false
  return (
    a.callId === b.callId &&
    a.toolName === b.toolName &&
    a.labelKey === b.labelKey &&
    a.closed === b.closed &&
    a.detailKey === b.detailKey &&
    a.suffix === b.suffix &&
    a.slideIndex === b.slideIndex &&
    a.items.length === b.items.length &&
    a.items.every((item, idx) => item === b.items[idx])
  )
}

let currentSlidesPreview: SlidesStreamPreviewState | null = null
const slidesStreamListeners = new Set<(state: SlidesStreamPreviewState | null) => void>()

export function getSlidesStreamState(): SlidesStreamPreviewState | null {
  return currentSlidesPreview
}

export function subscribeSlidesStreamState(
  listener: (state: SlidesStreamPreviewState | null) => void,
): () => void {
  slidesStreamListeners.add(listener)
  listener(currentSlidesPreview)
  return () => {
    slidesStreamListeners.delete(listener)
  }
}

export function publishSlidesStreams(streams: readonly AgentToolArgumentProjection[]): void {
  const activeStream = activeSlidesStream(streams)
  let next: SlidesStreamPreviewState | null = null
  if (activeStream) {
    const toolName = normalizeToolName(activeStream.toolName)
    const raw = activeStream.argumentsText
    const { labelKey, pendingPage = false } = TOOL_PRESENTATION[toolName]!
    const pendingScene = toolName === 'draft_put_json' &&
      extractStreamingJsonString(raw, ['kind'])?.value === 'scene'
    const detailKey = pendingScene ? 'appStreamPendingScene' : pendingPage ? 'appStreamPendingPage' : undefined
    const action = pendingPage ? undefined : extractStreamingJsonString(raw, ['action', 'op'])?.value
    const part = pendingPage ? undefined : extractStreamingJsonString(raw, ['partId', 'role', 'kind', 'layout', 'slide'])?.value
    const slideIndex = pendingPage || part ? undefined : extractStreamingJsonInt(raw, ['slide', 'slideIndex'])
    const extracted = pendingPage ? [] : extractAllStreamingJsonStrings(raw, [
      'title',
      'subtitle',
      'text',
      'heading',
      'label',
      'caption',
      'shape_type',
      'latex',
      'replace',
    ])
    const items = extracted
      .map((e) => e.value.trim())
      .filter((v) => v.length > 0 && v.length < 180)
      .slice(-5)
    const closed = extracted.length > 0 ? extracted[extracted.length - 1]!.closed : false

    next = {
      callId: activeStream.toolCallId,
      toolName,
      labelKey: pendingScene ? 'appStreamSceneContent' : labelKey,
      items,
      closed,
      ...(detailKey ? { detailKey } : {}),
      suffix: [action, part].filter(Boolean).join(' / '),
      ...(slideIndex !== undefined ? { slideIndex } : {}),
    }
  }

  if (samePreview(next, currentSlidesPreview)) {
    return
  }
  currentSlidesPreview = next
  for (const listener of slidesStreamListeners) listener(next)
}

export function SlidesStreamOverlay(): React.JSX.Element | null {
  const { t } = useI18n()
  const hud = useRef<HTMLElement>(null)
  const [activePreview, setActivePreview] = useState(currentSlidesPreview)
  const [exiting, setExiting] = useState(false)

  useEffect(() => subscribeSlidesStreamState((next) => {
    if (next) setActivePreview(next)
    setExiting(!next)
  }), [])

  // Keep the last text during the CSS exit. A new stream reverses it in place.
  useEffect(() => {
    if (!exiting || !activePreview) return
    let cancelled = false
    const transitions = hud.current?.getAnimations?.() ?? []
    void Promise.allSettled(transitions.map((a) => a.finished)).then(() => {
      if (!cancelled && !getSlidesStreamState()) setActivePreview(null)
    })
    return () => { cancelled = true }
  }, [exiting, activePreview])

  if (!activePreview) return null
  const latestRaw = activePreview.items.at(-1) ?? ''
  const page = activePreview.slideIndex === undefined
    ? undefined
    : t('appStreamPage', { page: activePreview.slideIndex + 1 })
  const suffix = [activePreview.suffix, page].filter(Boolean).join(' / ')
  const label = [t(activePreview.labelKey), suffix].filter(Boolean).join(' \u00b7 ')
  const previousItems =
    activePreview.items.length > 1 ? activePreview.items.slice(0, -1).slice(-2) : []

  return (
    <aside
      ref={hud}
      aria-hidden={exiting}
      className={`slides-stream-hud${exiting ? ' is-exiting' : ''}`}
      role="status"
      aria-live="polite"
    >
      <div className="slides-stream-hud-header">
        <span className="slides-stream-spinner" aria-hidden="true" />
        <span className="slides-stream-title">{label}</span>
      </div>
      {activePreview.detailKey && (
        <div className="slides-stream-detail">{t(activePreview.detailKey)}</div>
      )}
      {activePreview.items.length > 0 && (
        <ul className="slides-stream-list">
          {previousItems.map((item, idx) => (
            <li key={`${activePreview.callId}-prev-${idx}`}>
              <span>{item}</span>
            </li>
          ))}
          <li key={`${activePreview.callId}-latest`} className="is-latest">
            <span>{latestRaw}</span>
            {!activePreview.closed && !exiting && (
              <span className="slides-stream-caret" aria-hidden="true" />
            )}
          </li>
        </ul>
      )}
    </aside>
  )
}
