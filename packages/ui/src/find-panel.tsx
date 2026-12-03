import { useCallback, useEffect, useRef, useState } from 'react'
import type { FindOptions } from './find-text'
import { V2Icon } from './v2-sprite'

export interface FindPanelStrings {
  findPlaceholder: string
  replacePlaceholder: string
  matchCase: string
  wholeWord: string
  noResults: string
  prevMatch: string
  nextMatch: string
  closeEsc: string
  replace: string
  replaceAll: string
}

export interface FindTarget {
  readonly editable: boolean

  search(query: string, opts: FindOptions, activeIndex: number): number

  activate(index: number): void
  replaceOne(index: number, replacement: string): void
  replaceAll(replacement: string): void

  clear(): void

  onDocChanged(listener: () => void): () => void
}

export interface FindFocusRequest {
  field: 'find' | 'replace'
  nonce: number
}

interface FindPanelProps {
  target: FindTarget
  strings: FindPanelStrings
  onClose: () => void
  focusRequest?: FindFocusRequest
}

const SCAN_DEBOUNCE_MS = 150

export function FindPanel({ target, strings, onClose, focusRequest }: FindPanelProps) {
  const [query, setQuery] = useState('')
  const [replacement, setReplacement] = useState('')
  const [count, setCount] = useState(0)
  const [index, setIndex] = useState(0)
  const [matchCase, setMatchCase] = useState(false)
  const [wholeWord, setWholeWord] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)
  const replaceInputRef = useRef<HTMLInputElement>(null)
  const indexRef = useRef(0)
  const canEdit = target.editable

  const refresh = useCallback(
    (q: string, keepIndex = 0, opts?: Partial<FindOptions>) => {
      const n = target.search(q, { matchCase, wholeWord, ...opts }, keepIndex)
      const active = n === 0 ? 0 : Math.min(keepIndex, n - 1)
      setCount(n)
      setIndex(active)
      indexRef.current = active
      return n
    },
    [target, matchCase, wholeWord],
  )

  const refreshRef = useRef(refresh)
  refreshRef.current = refresh
  const timerRef = useRef<number | null>(null)
  const pendingKeepRef = useRef<'reset' | 'current'>('reset')
  const scheduleRefresh = useCallback((q: string, keep: 'reset' | 'current' = 'reset') => {
    if (timerRef.current !== null) window.clearTimeout(timerRef.current)
    pendingKeepRef.current = keep
    timerRef.current = window.setTimeout(() => {
      timerRef.current = null
      refreshRef.current(q, keep === 'current' ? indexRef.current : 0)
    }, SCAN_DEBOUNCE_MS)
  }, [])

  const flushPending = useCallback(
    (q: string) => {
      if (timerRef.current === null) return null
      window.clearTimeout(timerRef.current)
      timerRef.current = null
      const keep = pendingKeepRef.current
      return {
        count: refresh(q, keep === 'current' ? indexRef.current : 0),
        queryChanged: keep === 'reset',
      }
    },
    [refresh],
  )

  const targetRef = useRef(target)
  targetRef.current = target
  useEffect(() => {
    inputRef.current?.focus()
    inputRef.current?.select()
    return () => {
      if (timerRef.current !== null) window.clearTimeout(timerRef.current)

      targetRef.current.clear()
    }
  }, [])

  useEffect(() => {
    if (!focusRequest?.nonce) return
    const el =
      (focusRequest.field === 'replace' ? replaceInputRef.current : null) ?? inputRef.current
    el?.focus()
    el?.select()
  }, [focusRequest])

  const queryRef = useRef(query)
  queryRef.current = query
  useEffect(
    () =>
      target.onDocChanged(() => {
        if (queryRef.current) scheduleRefresh(queryRef.current, 'current')
      }),
    [target, scheduleRefresh],
  )

  const close = useCallback(() => {
    if (timerRef.current !== null) window.clearTimeout(timerRef.current)
    timerRef.current = null
    target.clear()
    onClose()
  }, [target, onClose])

  const step = useCallback(
    (dir: 1 | -1) => {
      const fresh = flushPending(query)
      const n = fresh ? fresh.count : count
      if (n === 0) return

      const next = fresh?.queryChanged
        ? indexRef.current
        : ((fresh ? indexRef.current : index) + dir + n) % n
      setIndex(next)
      indexRef.current = next
      target.activate(next)
    },
    [flushPending, query, count, index, target],
  )

  const replaceOne = useCallback(() => {
    if (!canEdit) return

    const fresh = flushPending(query)
    const n = fresh ? fresh.count : count
    const at = fresh ? indexRef.current : index
    if (at >= n) return
    target.replaceOne(at, replacement)
    const after = refresh(query, at)
    if (after > 0) target.activate(Math.min(at, after - 1))
  }, [canEdit, flushPending, count, index, replacement, query, refresh, target])

  const replaceAll = useCallback(() => {
    if (!canEdit) return
    const fresh = flushPending(query)
    const n = fresh ? fresh.count : count
    if (n === 0) return
    target.replaceAll(replacement)
    refresh(query)
  }, [canEdit, flushPending, count, replacement, query, refresh, target])

  return (
    <div className="find-panel">
      <div className="find-row">
        <input
          ref={inputRef}
          className="find-input"
          placeholder={strings.findPlaceholder}
          aria-label={strings.findPlaceholder}
          value={query}
          onChange={(e) => {
            setQuery(e.target.value)
            queryRef.current = e.target.value
            scheduleRefresh(e.target.value)
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') step(e.shiftKey ? -1 : 1)
            if (e.key === 'Escape') close()
          }}
        />
        <button
          type="button"
          className={`find-opt ${matchCase ? 'on' : ''}`}
          data-tip={strings.matchCase}
          aria-label={strings.matchCase}
          aria-pressed={matchCase}
          onClick={() => {
            setMatchCase(!matchCase)
            refresh(query, index, { matchCase: !matchCase })
          }}
        >
          Aa
        </button>
        <button
          type="button"
          className={`find-opt ${wholeWord ? 'on' : ''}`}
          data-tip={strings.wholeWord}
          aria-label={strings.wholeWord}
          aria-pressed={wholeWord}
          onClick={() => {
            setWholeWord(!wholeWord)
            refresh(query, index, { wholeWord: !wholeWord })
          }}
        >
          W
        </button>
        <span className="find-count" aria-live="polite">
          {query ? (count === 0 ? strings.noResults : `${index + 1}/${count}`) : ''}
        </span>
        <button
          type="button"
          className="find-btn"
          data-tip={strings.prevMatch}
          aria-label={strings.prevMatch}
          onClick={() => step(-1)}
          disabled={count === 0}
        >
          ‹
        </button>
        <button
          type="button"
          className="find-btn"
          data-tip={strings.nextMatch}
          aria-label={strings.nextMatch}
          onClick={() => step(1)}
          disabled={count === 0}
        >
          ›
        </button>
        <button
          type="button"
          className="find-btn find-close"
          data-tip={strings.closeEsc}
          aria-label={strings.closeEsc}
          onClick={close}
        >
          <V2Icon name="close" size={14} />
        </button>
      </div>
      {canEdit && (
        <div className="find-row">
          <input
            ref={replaceInputRef}
            className="find-input"
            placeholder={strings.replacePlaceholder}
            aria-label={strings.replacePlaceholder}
            value={replacement}
            onChange={(e) => setReplacement(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') replaceOne()
              if (e.key === 'Escape') close()
            }}
          />
          <button type="button" className="find-action" onClick={replaceOne} disabled={count === 0}>
            {strings.replace}
          </button>
          <button type="button" className="find-action" onClick={replaceAll} disabled={count === 0}>
            {strings.replaceAll}
          </button>
        </div>
      )}
    </div>
  )
}
