import { useRef, useState, type PointerEvent } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import type { PdfReviewedRegion } from '../shared/ipc'
import { Dropdown, V2Icon } from '@neuprose/ui'
import { geomDispSize, pdfRectToCss, type PageGeom } from './annotations'
import {
  extractTable,
  extractionRect,
  feedbackImage,
  numericValue,
  regionOcrResult,
  reviewedTableCsv,
  totalsWarning,
  type Region,
  type TableDraft,
  type ViewBox,
} from './extraction'
import type { TFunc } from './i18n/locale'
import type { OcrPageData } from './ocr-layer'
import './extraction.css'

type FeedbackStatus = NonNullable<PdfReviewedRegion['feedback']>['status']
type Feedback = {
  id: string
  region: Region
  image: string
  transcription: string
  label: string
  unreadable: boolean
  target: string
  status: FeedbackStatus
  recognition?: PdfReviewedRegion['recognition']
}

const restoredFeedback = (record: PdfReviewedRegion): Feedback => ({ id: record.id, region: { pageIndex: record.page - 1, rect: record.rect },
  image: '', transcription: record.text, label: record.label ?? '', unreadable: record.feedback?.unreadable ?? false,
  target: record.feedback?.target ?? '', status: record.feedback?.status ?? 'retained', recognition: record.recognition })

function isSavedFeedback(item: Feedback, record: PdfReviewedRegion) {
  const saved = restoredFeedback(record)
  return saved.id === item.id && saved.transcription === (item.unreadable ? '' : item.transcription.trim()) &&
    saved.label === item.label.trim() && saved.unreadable === item.unreadable && saved.target === item.target && saved.status === item.status
}

const STATUS_LABELS = {
  pending: 'extractPending',
  modified: 'extractModified',
  responded: 'extractResponded',
  retained: 'extractRetained',
} as const

export function ExtractionSelection({
  t,
  geom,
  pageIndex,
  pick,
}: {
  t: TFunc
  geom: PageGeom
  pageIndex: number
  pick: (region: Region) => void
}) {
  const origin = useRef<[number, number] | null>(null)
  const [box, setBox] = useState<ViewBox | null>(null)
  const point = (event: PointerEvent<HTMLDivElement>): [number, number] => {
    const bounds = event.currentTarget.getBoundingClientRect()
    return [
      Math.min(1, Math.max(0, (event.clientX - bounds.left) / bounds.width)),
      Math.min(1, Math.max(0, (event.clientY - bounds.top) / bounds.height)),
    ]
  }
  const move = (event: PointerEvent<HTMLDivElement>): ViewBox | null => {
    const first = origin.current
    if (!first) return null
    const [x, y] = point(event)
    return {
      left: Math.min(x, first[0]),
      top: Math.min(y, first[1]),
      width: Math.abs(x - first[0]),
      height: Math.abs(y - first[1]),
    }
  }
  const cancel = () => {
    origin.current = null
    setBox(null)
  }
  return (
    <div
      className="pdf-extraction-selection"
      aria-label={t('extractDrag')}
      onMouseDown={(event) => event.stopPropagation()}
      onMouseUp={(event) => event.stopPropagation()}
      onClick={(event) => event.stopPropagation()}
      onContextMenu={(event) => event.preventDefault()}
      onPointerDown={(event) => {
        if (!event.isPrimary || event.button !== 0) return
        event.currentTarget.setPointerCapture(event.pointerId)
        origin.current = point(event)
        event.preventDefault()
      }}
      onPointerMove={(event) => {
        if (event.isPrimary) setBox(move(event))
      }}
      onPointerCancel={cancel}
      onPointerUp={(event) => {
        if (!event.isPrimary) return
        const region = move(event)
        cancel()
        if (!region) return
        const size = geomDispSize(geom)
        const width = region.width * size.width,
          height = region.height * size.height
        if (width < 3 || height < 3) return
        pick({
          pageIndex,
          rect: extractionRect(geom, {
            left: region.left * size.width,
            top: region.top * size.height,
            width,
            height,
          }),
        })
      }}
    >
      {box && (
        <div
          className="pdf-extraction-mark"
          style={{
            left: `${box.left * 100}%`,
            top: `${box.top * 100}%`,
            width: `${box.width * 100}%`,
            height: `${box.height * 100}%`,
          }}
        />
      )}
    </div>
  )
}

export function ExtractionMark({
  geom,
  region,
  scale,
}: {
  geom: PageGeom
  region: Region
  scale: number
}) {
  return (
    <div
      className="pdf-extraction-mark"
      aria-hidden="true"
      style={pdfRectToCss(geom, region.rect, scale)}
    />
  )
}

async function encodeExport(text: string): Promise<string> {
  const reader = new FileReader()
  return new Promise((resolve, reject) => {
    reader.onload = () => resolve(String(reader.result).split(',')[1]!)
    reader.onerror = () => reject(reader.error)
    reader.readAsDataURL(new Blob([text]))
  })
}

export function PdfExtraction({
  t,
  doc,
  source,
  path,
  sha,
  active,
  enabled,
  armed,
  reviewed,
  stale,
  saveRegion,
  geometry,
  ocrPages,
  start,
  cancel,
  locate,
  close,
  notify,
}: {
  t: TFunc
  doc: PDFDocumentProxy
  source: string
  path: string
  sha: string | undefined
  active: boolean
  enabled: boolean
  armed: boolean
  reviewed?: readonly PdfReviewedRegion[]
  stale?: boolean
  saveRegion?: (id: string, region: PdfReviewedRegion | null) => Promise<boolean>
  geometry: (pageIndex: number) => PageGeom
  ocrPages: ReadonlyMap<number, OcrPageData>
  start: (pick: (region: Region) => void) => void
  cancel: () => void
  locate: (region: Region | null) => void
  close: () => void
  notify: (message: string) => void
}) {
  const [mode, setMode] = useState<'table' | 'feedback'>('table')
  const [rows, setRows] = useState('4')
  const [columns, setColumns] = useState('3')
  const [table, setTable] = useState<TableDraft | null>(null)
  const [feedback, setFeedback] = useState<Feedback[]>([])
  const [busy, setBusy] = useState(false)
  const [picked, setPicked] = useState<Region | null>(null)
  const [detail, setDetail] = useState<string | null>(null)
  const items = [...feedback, ...(reviewed ?? []).filter(row => !feedback.some(item => item.id === row.id)).map(restoredFeedback)]
  const r = Number(rows),
    c = Number(columns)
  const validGrid =
    Number.isInteger(r) && r >= 1 && r <= 50 && Number.isInteger(c) && c >= 1 && c <= 20
  const allConfirmed = table?.cells.every((row) => row.every((cell) => cell.confirmed)) ?? false
  const warning = table ? totalsWarning(table.cells) : []

  const select = () =>
    start((region) => {
      setPicked(region)
      if (mode === 'feedback') void createFeedback(region)
    })
  const readTable = async () => {
    if (!picked || !validGrid) return
    setBusy(true)
    setDetail(null)
    try {
      const page = await doc.getPage(picked.pageIndex + 1)
      setTable(
        await extractTable(
          page,
          picked,
          geometry(picked.pageIndex),
          r,
          c,
          ocrPages.get(picked.pageIndex)?.words ?? [],
        ),
      )
      locate(picked)
    } catch (error) {
      notify(error instanceof Error ? error.message : String(error))
    } finally {
      setBusy(false)
    }
  }
  const createFeedback = async (region: Region) => {
    setBusy(true)
    try {
      const image = await feedbackImage(
        await doc.getPage(region.pageIndex + 1),
        region,
        geometry(region.pageIndex),
      )
      const bytes = feedback.reduce((total, item) => total + item.image.length, image.length)
      if (bytes > 16_000_000) {
        notify(t('extractImageLimit'))
        return
      }
      setFeedback((items) => [
        ...items,
        {
          id: crypto.randomUUID(),
          region,
          image,
          transcription: '',
          label: '',
          unreadable: false,
          target: '',
          status: 'pending',
        },
      ])
      locate(region)
    } catch (error) {
      notify(error instanceof Error ? error.message : String(error))
    } finally {
      setBusy(false)
    }
  }
  const imageFor = async (item: Feedback) => item.image || feedbackImage(await doc.getPage(item.region.pageIndex + 1), item.region, geometry(item.region.pageIndex))
  const changeCell = (row: number, col: number, update: { text?: string; confirmed: boolean }) => {
    setTable(
      (previous) =>
        previous && {
          ...previous,
          cells: previous.cells.map((line, y) =>
            y === row ? line.map((cell, x) => (x === col ? { ...cell, ...update } : cell)) : line,
          ),
        },
    )
  }
  const changeFeedback = (
    id: string,
    update: Partial<Pick<Feedback, 'transcription' | 'label' | 'unreadable' | 'target' | 'status' | 'image' | 'recognition'>>,
  ) => {
    setFeedback(previous => {
      if (previous.some(item => item.id === id)) return previous.map(item => item.id === id ? { ...item, ...update } : item)
      const saved = reviewed?.find(item => item.id === id)
      return saved ? [...previous, { ...restoredFeedback(saved), ...update }] : previous
    })
  }
  const showFeedback = async (item: Feedback) => {
    locate(item.region)
    if (item.image) return
    try { changeFeedback(item.id, { image: await imageFor(item) }) }
    catch (error) { notify(error instanceof Error ? error.message : String(error)) }
  }
  const recognizeFeedback = async (item: Feedback) => {
    setBusy(true)
    try {
      const image = await imageFor(item)
      const lines = await window.pdfApi.ocrPage(image.split(',')[1]!)
      const recognition = regionOcrResult(lines, item.region, geometry(item.region.pageIndex))
      changeFeedback(item.id, { image, recognition, transcription: item.transcription || recognition.lines.map(line => line.text).join('\n').slice(0, 4000) })
    } catch {
      changeFeedback(item.id, { recognition: { status: 'unavailable', lines: [] } })
    } finally { setBusy(false) }
  }
  const persistFeedback = async (item: Feedback, remove = false) => {
    const existing = reviewed?.some(row => row.id === item.id)
    if (!remove && !saveRegion) return
    setBusy(true)
    try {
      const ok = !remove || existing ? await saveRegion?.(item.id, remove ? null : {
        id: item.id, page: item.region.pageIndex + 1, rect: item.region.rect, text: item.unreadable ? '' : item.transcription.trim(),
        ...(item.label.trim() ? { label: item.label.trim() } : {}),
        feedback: { unreadable: item.unreadable, target: item.target, status: item.status },
        ...(item.recognition ? { recognition: item.recognition } : {}),
      }) : true
      if (ok && remove) {
        setFeedback(previous => previous.filter(row => row.id !== item.id))
        locate(null)
      }
    } finally { setBusy(false) }
  }
  const save = async (extension: string, data: string) => {
    if (busy || !enabled) return
    setBusy(true)
    try {
      const name = source.replace(/\.pdf$/i, '') + extension
      const outcome = await window.pdfApi.exportAttachment(path, name, await encodeExport(data))
      if ('targetPath' in outcome) notify(t('attachmentsExported', { name }))
      else if (!('cancelled' in outcome)) notify(outcome.reason)
    } catch (error) {
      notify(error instanceof Error ? error.message : String(error))
    } finally {
      setBusy(false)
    }
  }
  const saveWorksheet = async () => {
    if (busy || !enabled || !table || !allConfirmed) return
    setBusy(true)
    try {
      const rows = table.cells.map(row => row.map(({ text }) => numericValue(text) ?? (text || null)))
      const result = await window.pdfApi.exportReviewedWorksheet(path, rows)
      if (result.ok) notify(t('attachmentsExported', { name: result.targetPath + ' · ' + result.sheetName }))
      else if ('reason' in result) notify(result.reason)
    } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
    finally { setBusy(false) }
  }
  const saveFeedback = async () => {
    if (busy || !enabled) return
    setBusy(true)
    try {
      const records = []
      let bytes = 0
      for (const { region, transcription, label, ...record } of items) {
        const image = await imageFor({ region, transcription, label, ...record })
        bytes += image.length
        if (bytes > 16_000_000) { notify(t('extractImageLimit')); return }
        records.push({ ...record, ...(label.trim() ? { label: label.trim() } : {}), image, page: region.pageIndex + 1,
          rect: region.rect, transcription: record.unreadable ? null : transcription || null })
      }
      await save('-feedback.json', JSON.stringify(
        {
          source,
          sourceSha256: sha,
          coordinateSystem: 'pdf-user-space',
          items: records,
        },
        null,
        2,
      ))
    } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
    finally { setBusy(false) }
  }

  return (
    <aside
      className="pdf-thumbs pdf-outline-pane pdf-extraction"
      hidden={!active}
      aria-label={t('extractTitle')}
    >
      <div className="pdf-outline-header">
        <span>{t('extractTitle')}</span>
        <button type="button" className="rb-icon" aria-label={t('aiCollapsePanel')} onClick={close}>
          <V2Icon name="close" size={14} />
        </button>
      </div>
      <div className="pdf-extraction-tools">
        <div className="pdf-extraction-actions">
          {(['table', 'feedback'] as const).map((kind) => (
            <button
              key={kind}
              type="button"
              aria-pressed={mode === kind}
              disabled={busy || armed}
              onClick={() => {
                if (kind !== mode) {
                  setMode(kind)
                  setPicked(null)
                  locate(null)
                }
              }}
            >
              {t(kind === 'table' ? 'extractTable' : 'extractFeedback')}
            </button>
          ))}
        </div>
        {!enabled && <p role="status">{t('extractSaved')}</p>}
        {stale && <p role="status">{t('ocrReviewStale')}</p>}
        {mode === 'table' && (
          <>
            <div className="pdf-extraction-actions">
              <label>
                {t('extractRows')}{' '}
                <input
                  type="number"
                  min={1}
                  max={50}
                  value={rows}
                  disabled={busy}
                  onChange={(event) => setRows(event.currentTarget.value)}
                />
              </label>
              <label>
                {t('extractColumns')}{' '}
                <input
                  type="number"
                  min={1}
                  max={20}
                  value={columns}
                  disabled={busy}
                  onChange={(event) => setColumns(event.currentTarget.value)}
                />
              </label>
            </div>
            {table && !picked && (
              <button type="button" onClick={() => locate(table.region)}>
                {t('extractLocate')}
              </button>
            )}
          </>
        )}
        <div className="pdf-extraction-actions">
          {armed ? (
            <button type="button" onClick={cancel}>
              {t('cancel')}
            </button>
          ) : (
            <button type="button" disabled={busy || !enabled} onClick={select}>
              {t('extractChoose')}
            </button>
          )}
          {mode === 'table' && (
            <button
              type="button"
              disabled={busy || armed || !enabled || !picked || !validGrid}
              onClick={() => void readTable()}
            >
              {t('extractRead')}
            </button>
          )}
        </div>
        {armed && <p role="status">{t('extractDrag')}</p>}
      </div>
      <div className="pdf-extraction-scroll">
        {mode === 'table' && table && (
          <>
            <p role="status">
              {t(
                table.method === 'text'
                  ? 'extractTextSource'
                  : table.method === 'ocr'
                    ? 'extractOcrSource'
                    : 'extractManualSource',
              )}
            </p>
            <div className="pdf-extraction-grid" tabIndex={0} aria-label={t('extractTable')}>
              <table>
                <tbody>
                  {table.cells.map((line, row) => (
                    <tr key={row}>
                      {line.map((cell, col) => {
                        const label = t('extractCell', { row: row + 1, column: col + 1 })
                        return (
                          <td key={col} data-uncertain={cell.uncertain && !cell.confirmed}>
                            <div className="pdf-extraction-cell">
                              <button
                                type="button"
                                aria-pressed={detail === label}
                                title={t('extractLocate')}
                                onClick={() => {
                                  setDetail(label)
                                  locate({ pageIndex: table.region.pageIndex, rect: cell.rect })
                                }}
                              >
                                {label}
                              </button>
                              <input
                                type="checkbox"
                                aria-label={t('extractConfirmCell', { cell: label })}
                                disabled={busy || !enabled}
                                title={t('extractConfirmCell', { cell: label })}
                                checked={cell.confirmed}
                                onChange={(event) =>
                                  changeCell(row, col, { confirmed: event.currentTarget.checked })
                                }
                              />
                              <input
                                className="pdf-extraction-cell-value"
                                aria-label={label}
                                maxLength={2048}
                                value={cell.text}
                                disabled={busy || !enabled}
                                onChange={(event) =>
                                  changeCell(row, col, {
                                    text: event.currentTarget.value,
                                    confirmed: false,
                                  })
                                }
                              />
                            </div>
                          </td>
                        )
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {warning.length > 0 && (
              <p className="pdf-extraction-warning" role="status">
                {t('extractTotals', { columns: warning.join(', ') })}
              </p>
            )}
            <p>{t('extractExportHelp')}</p>
            <button
              type="button"
              disabled={!allConfirmed || !enabled || busy || armed}
              onClick={() => void save('-reviewed-table.csv', reviewedTableCsv(table.cells))}
            >
              {t('extractExportTable')}
            </button>
            <button type="button" disabled={!allConfirmed || !enabled || busy || armed} onClick={() => void saveWorksheet()}>
              {t('extractExportWorksheet')}
            </button>
          </>
        )}
        {mode === 'feedback' && items.length > 0 && (
          <>
            {items.map((item, index) => (
              <article className="pdf-extraction-feedback" key={item.id}>
                <h3>{t('extractItem', { index: index + 1, page: item.region.pageIndex + 1 })}</h3>
                {item.image && <img src={item.image} alt={t('extractEvidence')} />}
                <div className="pdf-extraction-actions">
                  <button type="button" onClick={() => void showFeedback(item)}>
                    {t('extractLocate')}
                  </button>
                  <button type="button" disabled={busy || armed || !enabled} onClick={() => void recognizeFeedback(item)}>
                    {t('extractRunOcr')}
                  </button>
                  <button
                    type="button"
                    disabled={busy || armed || !enabled}
                    onClick={() => void persistFeedback(item, true)}
                  >
                    {t('extractRemoveFeedback')}
                  </button>
                </div>
                {item.recognition && (item.recognition.lines.length ? (
                  <details open>
                    <summary>{t('ocrReviewOriginal')}</summary>
                    {item.recognition.lines.some(line => line.uncertain) && <p className="pdf-extraction-warning" role="status">{t('extractUncertainOcr')}</p>}
                    <ul>
                      {item.recognition.lines.map((line, i) => <li key={i}>
                        <button type="button" className={line.uncertain ? 'pdf-extraction-warning' : undefined}
                          onClick={() => locate({ pageIndex: item.region.pageIndex, rect: line.rect })}>{line.text}</button>
                      </li>)}
                    </ul>
                  </details>
                ) : <p className="pdf-extraction-warning" role="status">{t('extractOcrFailed')}</p>)}
                <label>
                  <input
                    type="checkbox"
                    checked={item.unreadable}
                    disabled={busy || !enabled}
                    onChange={(event) =>
                      changeFeedback(item.id, { unreadable: event.currentTarget.checked })
                    }
                  />{' '}
                  {t('extractUnreadable')}
                </label>
                <label className="pdf-extraction-field">
                  {t('extractTranscript')}
                  <textarea
                    rows={2}
                    maxLength={4000}
                    value={item.unreadable ? '' : item.transcription}
                    disabled={item.unreadable || busy || !enabled}
                    onChange={(event) =>
                      changeFeedback(item.id, { transcription: event.currentTarget.value })
                    }
                  />
                </label>
                <label className="pdf-extraction-field">
                  {t('extractRegionLabel')}
                  <input maxLength={128} value={item.label} disabled={busy || !enabled}
                    onChange={(event) => changeFeedback(item.id, { label: event.currentTarget.value })} />
                </label>
                <button type="button" disabled={busy || !enabled || !saveRegion || (!item.unreadable && !item.transcription.trim() && !item.label.trim())}
                  onClick={() => void persistFeedback(item)}>{t(item.unreadable ? 'save' : 'extractConfirmRegion')}</button>
                {reviewed?.some(row => isSavedFeedback(item, row)) && <span role="status">{t('compareReviewed')}</span>}
                <label className="pdf-extraction-field">
                  {t('extractTarget')}
                  <input
                    maxLength={2048}
                    value={item.target}
                    disabled={busy || !enabled}
                    onChange={(event) =>
                      changeFeedback(item.id, { target: event.currentTarget.value })
                    }
                  />
                </label>
                <label className="pdf-extraction-field">
                  {t('extractStatus')}
                  <Dropdown<FeedbackStatus>
                    ariaLabel={t('extractStatus')}
                    value={item.status}
                    disabled={busy || !enabled}
                    options={(Object.keys(STATUS_LABELS) as FeedbackStatus[]).map((status) => ({
                      value: status,
                      label: t(STATUS_LABELS[status]),
                    }))}
                    onPick={(status) => changeFeedback(item.id, { status })}
                  />
                </label>
              </article>
            ))}
            <button
              disabled={!enabled || busy || armed}
              type="button"
              onClick={() => void saveFeedback()}
            >
              {t('extractExportFeedback')}
            </button>
          </>
        )}
      </div>
    </aside>
  )
}
