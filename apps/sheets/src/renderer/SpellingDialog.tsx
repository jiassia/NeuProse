import { useEffect, useMemo, useRef, useState } from 'react'
import { V2Icon } from '@neuprose/ui'

import { useI18n } from './i18n/locale'
import {
  collectWorkbookTextCells,
  indexOfWordOf,
  replaceInRichDoc,
  replaceSuggestion,
  runSheetSpellCheck,
  type RichDoc,
  type SpellCellRef,
  type SpellFinding,
  type SpellSnapshot,
} from './spell-check'
import { loadLearnedWords, saveLearnedWords } from './spellcheck-pref'

interface SpellWorkbookLike {
  getSheets(): { getSheetId(): string; getSheetName(): string }[] | null
  getSnapshot(): unknown
  getSheetBySheetId(sheetId: string): SpellWorksheetLike | null
}

interface SpellWorksheetLike {
  getRange(row: number, column: number): { setValue(value: string): unknown }
}

const findingKey = (finding: SpellFinding): string =>
  `${finding.cell.sheetId}:${finding.cell.address}:${finding.word}`

const excerpt = (text: string, at: number, keep = 90): string => {
  if (text.length <= keep) return text
  const start = Math.max(0, Math.min(at - Math.floor(keep / 3), text.length - keep))
  return `${start > 0 ? '…' : ''}${text.slice(start, start + keep)}${start + keep < text.length ? '…' : ''}`
}

function liveCell(
  snapshot: SpellSnapshot,
  sheetId: string,
  row: number,
  column: number,
): SpellCellRef | null {
  const cell = snapshot.sheets[sheetId]?.cellData?.[String(row)]?.[String(column)]
  if (!cell || typeof cell.v !== 'string') return null
  return { sheetId, sheetName: '', address: '', row, column, text: cell.v }
}

export function SpellingDialog({
  onClose,
  getWorkbook,
  isWithheld,
  onJumpTo,
  lazyNote,
  sessionIgnoredRef,
  setMessage,
}: {
  readonly onClose: () => void

  readonly getWorkbook: () => SpellWorkbookLike | null

  readonly isWithheld: (sheetId: string, row: number, column: number) => boolean
  readonly onJumpTo: (sheetId: string, row: number, column: number) => void

  readonly lazyNote: string

  readonly sessionIgnoredRef: { readonly current: Set<string> }
  readonly setMessage: (message: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [phase, setPhase] = useState<'done' | 'unavailable'>('done')
  const [findings, setFindings] = useState<readonly SpellFinding[]>([])
  const [selectedKey, setSelectedKey] = useState<string | null>(null)
  const [truncated, setTruncated] = useState(false)
  const learnedRef = useRef<Set<string>>(new Set())

  const startRun = () => {
    setSelectedKey(null)
    setTruncated(false)
    setFindings([])
    const engine = window.nativeSpell
    const workbook = getWorkbook()
    const sheets = workbook?.getSheets()
    if (!engine || !workbook || !sheets || sheets.length === 0) {
      setPhase('unavailable')
      return
    }
    setPhase('done')
    learnedRef.current = new Set(loadLearnedWords().map((word) => word.toLowerCase()))

    const { cells, truncated: capped } = collectWorkbookTextCells(
      workbook.getSnapshot() as SpellSnapshot,
      sheets.map((sheet) => ({
        sheetId: sheet.getSheetId(),
        sheetName: sheet.getSheetName(),
      })),
      isWithheld,
    )
    setTruncated(capped)
    setFindings(runSheetSpellCheck(cells, engine, learnedRef.current, sessionIgnoredRef.current))
  }

  useEffect(() => {
    startRun()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  const dropFinding = (key: string): void => {
    setFindings((previous) => previous.filter((finding) => findingKey(finding) !== key))
    setSelectedKey((current) => (current === key ? null : current))
  }

  const ignoreAll = (word: string): void => {
    sessionIgnoredRef.current.add(word.toLowerCase())
    setFindings((previous) => previous.filter((finding) => finding.word !== word))
    setSelectedKey(null)
    setMessage(t('appSpellIgnoredAll', { word }))
  }

  const learnWord = (word: string): void => {
    const lowered = word.toLowerCase()
    learnedRef.current.add(lowered)
    saveLearnedWords([...learnedRef.current])
    setFindings((previous) => previous.filter((finding) => finding.word !== word))
    setSelectedKey(null)
    setMessage(t('appSpellLearned', { word }))
  }

  const applyToCell = (finding: SpellFinding, suggestion: string): boolean => {
    const workbook = getWorkbook()
    const worksheet = workbook?.getSheetBySheetId(finding.cell.sheetId)
    if (!workbook || !worksheet) return false
    const snapshot = workbook.getSnapshot() as SpellSnapshot
    const live = liveCell(snapshot, finding.cell.sheetId, finding.cell.row, finding.cell.column)
    if (live === null) return false
    const rich = (
      snapshot.sheets[finding.cell.sheetId]?.cellData?.[String(finding.cell.row)]?.[
        String(finding.cell.column)
      ] as { p?: RichDoc } | undefined
    )?.p
    if (rich !== undefined && rich !== null) {
      const doc = replaceInRichDoc(rich, finding.word, suggestion)
      if (doc === null) return false

      const range = worksheet.getRange(finding.cell.row, finding.cell.column) as unknown as {
        setValues(values: { v: string; p: RichDoc }[][]): unknown
      }
      range.setValues([[{ v: replaceSuggestion(live.text, finding.word, suggestion), p: doc }]])
      return true
    }
    const next = replaceSuggestion(live.text, finding.word, suggestion)
    if (next === live.text) return false
    worksheet.getRange(finding.cell.row, finding.cell.column).setValue(next)
    return true
  }

  const applySuggestion = (finding: SpellFinding, suggestion: string): void => {
    if (applyToCell(finding, suggestion)) {
      dropFinding(findingKey(finding))
      setMessage(t('appSpellChanged', { address: finding.cell.address }))
    } else {
      setMessage(t('appSpellChangeFailed', { address: finding.cell.address }))
    }
  }

  const replaceAll = (finding: SpellFinding, suggestion: string): void => {
    const same = findings.filter((entry) => entry.word === finding.word)
    let changed = 0
    for (const entry of same) {
      if (applyToCell(entry, suggestion)) changed += 1
    }
    if (changed > 0) {
      setFindings((previous) => previous.filter((entry) => entry.word !== finding.word))
      setSelectedKey(null)
      setMessage(t('appSpellChangedAll', { word: finding.word, count: String(changed) }))
    } else {
      setMessage(t('appSpellChangeFailed', { address: finding.cell.address }))
    }
  }

  const selected = useMemo(
    () => findings.find((finding) => findingKey(finding) === selectedKey) ?? null,
    [findings, selectedKey],
  )

  const statusLine = () => {
    if (phase === 'unavailable') return t('appSpellUnavailable')
    if (findings.length === 0) return t('appSpellNone')
    return t('appSpellFindings', { count: String(findings.length) })
  }

  return (
    <div
      className="find-replace-panel"
      role="dialog"
      aria-label={t('appSpellTitle')}
      onKeyDown={(event) => {
        if (event.key === 'Escape') {
          event.stopPropagation()
          onClose()
        }
      }}
    >
      <header>
        {t('appSpellTitle')}
        <button type="button" className="fr-close" aria-label={t('dlgClose')} onClick={onClose}>
          <V2Icon name="close" size={14} />
        </button>
      </header>
      <div className="fr-status" role="status">
        {statusLine()}
        {lazyNote ? ` ${lazyNote}` : ''}
        {truncated ? ` ${t('appSpellTruncated')}` : ''}
      </div>
      {findings.length > 0 && (
        <div className="fr-results">
          <table>
            <thead>
              <tr>
                <th>{t('dlgFrResultCell')}</th>
                <th>{t('dlgFrResultValue')}</th>
                <th>{t('appSpellColWord')}</th>
              </tr>
            </thead>
            <tbody>
              {findings.map((finding) => {
                const key = findingKey(finding)
                return (
                  <tr
                    key={key}
                    className={key === selectedKey ? 'spell-selected' : undefined}
                    onClick={() => {
                      setSelectedKey(key)
                      onJumpTo(finding.cell.sheetId, finding.cell.row, finding.cell.column)
                    }}
                  >
                    <td>{`${finding.cell.sheetName}!${finding.cell.address}`}</td>
                    <td>
                      {excerpt(finding.cell.text, indexOfWordOf(finding.cell.text, finding.word))}
                    </td>
                    <td>{finding.word}</td>
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      )}
      {selected && (
        <div className="spell-detail">
          <div className="spell-detail-text">
            <strong>{`${selected.cell.sheetName}!${selected.cell.address}`}</strong>
            <span>
              {excerpt(selected.cell.text, indexOfWordOf(selected.cell.text, selected.word), 160)}
            </span>
          </div>
          <div className="spell-suggestions">
            {selected.suggestions.length === 0 && (
              <span className="spell-no-suggestion">{t('appSpellNoSuggestions')}</span>
            )}
            {selected.suggestions.map((suggestion) => (
              <button
                key={suggestion}
                type="button"
                className="spell-suggestion"
                onClick={() => applySuggestion(selected, suggestion)}
              >
                {suggestion}
              </button>
            ))}
          </div>
          <div className="spell-actions">
            <button type="button" onClick={() => dropFinding(findingKey(selected))}>
              {t('appSpellIgnore')}
            </button>
            <button type="button" onClick={() => ignoreAll(selected.word)}>
              {t('appSpellIgnoreAll')}
            </button>
            <button type="button" onClick={() => learnWord(selected.word)}>
              {t('appSpellLearn')}
            </button>
            {selected.suggestions[0] !== undefined && (
              <button type="button" onClick={() => replaceAll(selected, selected.suggestions[0]!)}>
                {t('appSpellReplaceAll', { suggestion: selected.suggestions[0] })}
              </button>
            )}
          </div>
        </div>
      )}
      <div className="dialog-actions fr-actions">
        <button type="button" onClick={startRun}>
          {t('appSpellRecheck')}
        </button>
        <button type="button" onClick={onClose}>
          {t('dlgClose')}
        </button>
      </div>
    </div>
  )
}
