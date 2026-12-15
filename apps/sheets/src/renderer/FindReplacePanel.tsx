import { useEffect, useMemo, useRef, useState } from 'react'
import { ComboBox, Dropdown, V2Icon } from '@neuprose/ui'
import type { Observable } from 'rxjs'
import type { Workbook } from '@univerjs/core'
import {
  createInitFindReplaceState,
  FindBy,
  FindDirection,
  FindScope,
  type IFindReplaceService,
  type IFindReplaceState,
  type IReplaceAllResult,
} from '@univerjs/find-replace'
import type { RangeBounds } from '@neuprose/xlsx-gateway/domain/cell-address'

import { useI18n } from './i18n/locale'
import {
  buildFindAllRows,
  currentMatchAddress,
  FIND_HISTORY_KEY,
  getSessionMatches,
  hasUncommittedQuery,
  hideReplace,
  loadHistory,
  pushHistory,
  REPLACE_HISTORY_KEY,
} from './find-replace-session'

const RESULTS_DISPLAY_LIMIT = 500

function useObservableValue<T>(observable: Observable<T>, initial: T): T {
  const [value, setValue] = useState<T>(initial)
  useEffect(() => {
    const subscription = observable.subscribe(setValue)
    return () => subscription.unsubscribe()
  }, [observable])
  return value
}

function useFindReplaceState(service: IFindReplaceService): IFindReplaceState {
  const [value, setValue] = useState<IFindReplaceState>(() => ({
    ...createInitFindReplaceState(),
    revealed: service.revealed,
    replaceRevealed: service.replaceRevealed,
  }))
  useEffect(() => {
    const subscription = service.state$.subscribe((state) =>
      setValue({
        ...state,
        revealed: service.revealed,
        replaceRevealed: service.replaceRevealed,
      }),
    )
    return () => subscription.unsubscribe()
  }, [service])
  return value
}

export function FindReplacePanel({
  service,
  getWorkbook,
  onJumpTo,
  onClose,
  registerContainer,
}: {
  readonly service: IFindReplaceService
  readonly getWorkbook: () => Workbook | null
  readonly onJumpTo: (sheetId: string, bounds: RangeBounds) => void
  readonly onClose: () => void

  readonly registerContainer: (element: HTMLElement) => () => void
}): React.JSX.Element | null {
  const { t } = useI18n()
  const state = useFindReplaceState(service)
  const currentMatch = useObservableValue(service.currentMatch$, null)
  const replaceables = useObservableValue(service.replaceables$, [])

  const [showResults, setShowResults] = useState(false)
  const [replaceReport, setReplaceReport] = useState<IReplaceAllResult | null>(null)
  const [findHistory, setFindHistory] = useState<string[]>(() =>
    loadHistory(globalThis.localStorage, FIND_HISTORY_KEY),
  )
  const [replaceHistory, setReplaceHistory] = useState<string[]>(() =>
    loadHistory(globalThis.localStorage, REPLACE_HISTORY_KEY),
  )
  const [position, setPosition] = useState<{ x: number; y: number } | null>(null)

  const [replaceString, setReplaceString] = useState('')
  const replaceStringRef = useRef('')

  const findInputRef = useRef<HTMLInputElement>(null)
  const panelRef = useRef<HTMLDivElement>(null)
  const composingRef = useRef(false)
  const liveSearchTimer = useRef<number | null>(null)

  const revealed = state.revealed
  const replaceTab = state.replaceRevealed

  useEffect(() => {
    if (!revealed) return
    const element = panelRef.current
    if (!element) return
    return registerContainer(element)
  }, [revealed, registerContainer])

  useEffect(() => {
    if (revealed) findInputRef.current?.focus()
  }, [revealed, replaceTab])

  useEffect(() => {
    if (revealed) service.changeReplaceString(replaceStringRef.current)
  }, [revealed, service])

  const cancelLiveSearch = (): void => {
    if (liveSearchTimer.current === null) return
    window.clearTimeout(liveSearchTimer.current)
    liveSearchTimer.current = null
  }

  useEffect(() => {
    if (!revealed) {
      composingRef.current = false
      if (liveSearchTimer.current !== null) window.clearTimeout(liveSearchTimer.current)
      liveSearchTimer.current = null
      setShowResults(false)
      setReplaceReport(null)
      setPosition(null)
    }
  }, [revealed])

  useEffect(
    () => () => {
      if (liveSearchTimer.current !== null) window.clearTimeout(liveSearchTimer.current)
    },
    [],
  )

  const onQueryChange = (value: string): void => {
    setReplaceReport(null)
    service.changeInputtingFindString(value)

    cancelLiveSearch()
    if (replaceTab || composingRef.current) return

    liveSearchTimer.current = window.setTimeout(() => {
      liveSearchTimer.current = null
      if (!composingRef.current) service.changeFindString(value)
    }, 400)
  }

  const showFindTab = (): void => {
    cancelLiveSearch()
    hideReplace(service)
  }

  const showReplaceTab = (): void => {
    cancelLiveSearch()
    const typed = state.inputtingFindString
    service.revealReplace()
    if (typed !== service.getFindString()) service.changeInputtingFindString(typed)
  }

  const rememberQueries = (): void => {
    setFindHistory(
      pushHistory(globalThis.localStorage, FIND_HISTORY_KEY, state.inputtingFindString),
    )
    if (replaceTab && replaceString !== '') {
      setReplaceHistory(pushHistory(globalThis.localStorage, REPLACE_HISTORY_KEY, replaceString))
    }
  }

  const findStep = (direction: 'next' | 'previous'): void => {
    if (state.inputtingFindString.trim() === '') return
    cancelLiveSearch()
    rememberQueries()
    if (state.findString === state.inputtingFindString) {
      if (direction === 'next') service.moveToNextMatch()
      else service.moveToPreviousMatch()
    } else {
      service.changeFindString(state.inputtingFindString)
      service.find()
    }
  }

  const onFindAll = (): void => {
    if (state.inputtingFindString.trim() === '') return
    cancelLiveSearch()
    rememberQueries()
    if (state.findString !== state.inputtingFindString) {
      service.changeFindString(state.inputtingFindString)
      service.find()
    }
    setShowResults(true)
  }

  const onReplace = (): void => {
    if (hasUncommittedQuery(state)) return
    rememberQueries()
    void service.replace()
  }

  const onReplaceAll = (): void => {
    if (hasUncommittedQuery(state)) return
    rememberQueries()
    void service.replaceAll().then(setReplaceReport)
  }

  const onHeaderPointerDown = (event: React.PointerEvent<HTMLElement>): void => {
    if (event.button !== 0 || (event.target as HTMLElement).closest('button')) return
    const panel = (event.currentTarget as HTMLElement).parentElement
    if (!panel) return
    const rect = panel.getBoundingClientRect()
    const offsetX = event.clientX - rect.left
    const offsetY = event.clientY - rect.top
    const onMove = (move: PointerEvent): void => {
      setPosition({
        x: Math.min(Math.max(move.clientX - offsetX, 8), window.innerWidth - 120),
        y: Math.min(Math.max(move.clientY - offsetY, 8), window.innerHeight - 60),
      })
    }
    const onUp = (): void => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }

  const queryPending = hasUncommittedQuery(state)
  const results = useMemo(() => {
    if (!showResults || !revealed || queryPending) return null
    const workbook = getWorkbook()
    if (!workbook) return null
    return buildFindAllRows(getSessionMatches(service), workbook, RESULTS_DISPLAY_LIMIT)


    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    showResults,
    revealed,
    queryPending,
    state.findString,
    getWorkbook,
    service,
    state.matchesCount,
    state.findCompleted,
    replaceables,
  ])

  if (!revealed) return null

  const findDisabled = state.inputtingFindString.trim() === ''
  const replaceDisabled =
    queryPending || state.matchesCount === 0 || currentMatch?.replaceable !== true
  const replaceAllDisabled = queryPending || replaceables.length === 0
  const address = !queryPending && state.matchesPosition > 0 ? currentMatchAddress(currentMatch) : ''
  const matchesLabel =
    queryPending ? '' : state.matchesCount > 0
      ? t('dlgFrMatches', {
          position: state.matchesPosition > 0 ? String(state.matchesPosition) : '–',
          count: String(state.matchesCount),
        })
      : state.findCompleted && state.findString !== ''
        ? t('dlgFrNoMatch')
        : ''

  return (
    <div
      ref={panelRef}
      className="find-replace-panel"
      role="dialog"
      aria-label={t('dlgFrTitle')}
      style={position ? { left: position.x, top: position.y, right: 'auto' } : undefined}
      onKeyDown={(event) => {
        if (event.nativeEvent.isComposing || event.keyCode === 229) return
        if (event.key === 'Escape') {
          event.stopPropagation()
          onClose()
        }
      }}
    >
      <header onPointerDown={onHeaderPointerDown}>
        {t('dlgFrTitle')}
        <button type="button" className="fr-close" aria-label={t('dlgClose')} onClick={onClose}>
          <V2Icon name="close" size={14} />
        </button>
      </header>
      <div className="dialog-tabs" role="tablist">
        <button
          type="button"
          role="tab"
          aria-selected={!replaceTab}
          className={replaceTab ? '' : 'active'}
          onClick={showFindTab}
        >
          {t('dlgFrTabFind')}
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={replaceTab}
          className={replaceTab ? 'active' : ''}
          onClick={showReplaceTab}
        >
          {t('dlgFrTabReplace')}
        </button>
      </div>
      <div className="fr-grid">
        <label>
          {t('dlgFrFindWhat')}
          <ComboBox
            inputRef={findInputRef}
            aria-label={t('dlgFrFindWhat')}
            suggestions={findHistory}
            value={state.inputtingFindString}
            onValueChange={onQueryChange}
            onCompositionStart={() => {
              composingRef.current = true
              cancelLiveSearch()
            }}
            onCompositionEnd={(event) => {
              composingRef.current = false
              onQueryChange((event.target as HTMLInputElement).value)
            }}
            onKeyDown={(event) => {
              if (composingRef.current || event.nativeEvent.isComposing || event.keyCode === 229) return
              if (event.key === 'Enter') findStep(event.shiftKey ? 'previous' : 'next')
            }}
          />
        </label>
        {replaceTab && (
          <>
            <label>
              {t('dlgFrReplaceWith')}
              <ComboBox
                aria-label={t('dlgFrReplaceWith')}
                suggestions={replaceHistory}
                value={replaceString}
                onValueChange={(value) => {
                  setReplaceReport(null)
                  replaceStringRef.current = value
                  setReplaceString(value)
                  service.changeReplaceString(value)
                }}
                onKeyDown={(event) => {
                  if (event.nativeEvent.isComposing || event.keyCode === 229) return
                  if (event.key === 'Enter') findStep(event.shiftKey ? 'previous' : 'next')
                }}
              />
            </label>
          </>
        )}
        <div className="fr-options">
          <label>
            {t('dlgFrScope')}
            <Dropdown<FindScope>
              ariaLabel={t('dlgFrScope')}
              value={state.findScope}
              options={[
                { value: FindScope.SUBUNIT, label: t('dlgFrScopeSheet') },
                { value: FindScope.UNIT, label: t('dlgFrScopeWorkbook') },
              ]}
              onPick={(scope) => service.changeFindScope(scope)}
            />
          </label>
          <label>
            {t('dlgFrOrder')}
            <Dropdown<FindDirection>
              ariaLabel={t('dlgFrOrder')}
              value={state.findDirection}
              options={[
                { value: FindDirection.ROW, label: t('dlgFrOrderRow') },
                { value: FindDirection.COLUMN, label: t('dlgFrOrderColumn') },
              ]}
              onPick={(direction) => service.changeFindDirection(direction)}
            />
          </label>
          <label>
            {t('dlgFrLookIn')}
            <Dropdown<FindBy>
              ariaLabel={t('dlgFrLookIn')}
              value={state.findBy}
              options={[
                { value: FindBy.VALUE, label: t('dlgFrLookInValue') },
                { value: FindBy.FORMULA, label: t('dlgFrLookInFormula') },
              ]}
              onPick={(findBy) => service.changeFindBy(findBy)}
            />
          </label>
        </div>
        <div className="fr-checks">
          <label className="dialog-check">
            <input
              type="checkbox"
              checked={state.caseSensitive}
              onChange={(event) => service.changeCaseSensitive(event.target.checked)}
            />
            {t('dlgFrMatchCase')}
          </label>
          <label className="dialog-check">
            <input
              type="checkbox"
              checked={state.matchesTheWholeCell}
              onChange={(event) => service.changeMatchesTheWholeCell(event.target.checked)}
            />
            {t('dlgFrMatchCell')}
          </label>
        </div>
      </div>
      <div className="fr-status" role="status">
        {replaceReport
          ? t('dlgFrReplacedAll', {
              count: String(replaceReport.success),
            }) +
            (replaceReport.failure > 0
              ? ` (${t('dlgFrReplaceFailed', { count: String(replaceReport.failure) })})`
              : '')
          : address && state.matchesCount > 0 ? `${matchesLabel} · ${address}` : matchesLabel}
      </div>
      <div className="dialog-actions fr-actions">
        <button type="button" disabled={findDisabled} onClick={onFindAll}>
          {t('dlgFrFindAll')}
        </button>
        <button type="button" disabled={findDisabled} onClick={() => findStep('previous')}>
          {t('dlgFrFindPrev')}
        </button>
        <button type="button" disabled={findDisabled} onClick={() => findStep('next')}>
          {t('dlgFrFindNext')}
        </button>
        {replaceTab && (
          <>
            <button type="button" disabled={replaceDisabled} onClick={onReplace}>
              {t('dlgFrReplace')}
            </button>
            <button type="button" disabled={replaceAllDisabled} onClick={onReplaceAll}>
              {t('dlgFrReplaceAll')}
            </button>
          </>
        )}
        <button type="button" onClick={onClose}>
          {t('dlgClose')}
        </button>
      </div>
      {showResults && results && (
        <div className="fr-results">
          <table>
            <thead>
              <tr>
                <th>{t('dlgFrResultSheet')}</th>
                <th>{t('dlgFrResultCell')}</th>
                <th>{t('dlgFrResultValue')}</th>
              </tr>
            </thead>
            <tbody>
              {results.rows.map((row) => (
                <tr
                  key={`${row.sheetId}:${row.address}`}
                  onClick={() => onJumpTo(row.sheetId, row.bounds)}
                >
                  <td>{row.sheetName}</td>
                  <td>{row.address}</td>
                  <td>{row.content}</td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="fr-results-count">
            {results.total > results.rows.length
              ? t('dlgFrResultsTruncated', {
                  shown: String(results.rows.length),
                  count: String(results.total),
                })
              : t('dlgFrResultsCount', { count: String(results.total) })}
          </div>
        </div>
      )}
    </div>
  )
}
