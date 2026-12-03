import { useCallback, useEffect, useRef, useState } from 'react'
import type { PrintDuplex, PrintPaper, PrinterInfo } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { parsePrintRange } from '../print-range'
import { clearPrintZoom, setPrintZoom } from '../print-zoom'

type RangeMode = 'all' | 'current' | 'custom'

const DEFAULT_PRINTER = ''
const SYSTEM_DIALOG = '\u0000system-dialog'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']

const pvPages = (): HTMLElement[] => [
  ...document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page'),
]

function paperOfPreview(): PrintPaper | undefined {
  const page = pvPages()[0]
  if (!page) return undefined
  const w = page.offsetWidth
  const h = page.offsetHeight
  if (!(w > 0) || !(h > 0)) return undefined
  return { widthTwips: Math.round(w * 15), heightTwips: Math.round(h * 15) }
}

export function PrintDialog({
  onClose,
  setStatus,
}: {
  onClose: () => void
  setStatus: (s: string) => void
}) {
  const { t } = useI18n()
  const [pageCount, setPageCount] = useState(0)
  const [page, setPage] = useState(0)
  const [rangeMode, setRangeMode] = useState<RangeMode>('all')
  const [customRange, setCustomRange] = useState('')
  const [printing, setPrinting] = useState(false)
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [deviceName, setDeviceName] = useState(IS_MAC ? SYSTEM_DIALOG : DEFAULT_PRINTER)
  const [copies, setCopies] = useState(1)
  const [collate, setCollate] = useState(true)
  const [duplex, setDuplex] = useState<PrintDuplex>('simplex')
  const systemDialog = deviceName === SYSTEM_DIALOG
  const paneRef = useRef<HTMLDivElement | null>(null)
  const hostRef = useRef<HTMLDivElement | null>(null)

  useEffect(() => {
    let last = -1
    const timer = window.setInterval(() => {
      const n = pvPages().length
      if (n > 0 && n === last) setPageCount(n)
      last = n
    }, 250)
    return () => window.clearInterval(timer)
  }, [])

  useEffect(() => {
    let alive = true
    window.desktop
      .listPrinters()
      .then((list) => {
        if (alive) setPrinters(list)
      })
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose])

  const current = Math.min(page, Math.max(0, pageCount - 1))
  const ready = pageCount > 0

  const selected: number[] | null =
    rangeMode === 'all'
      ? Array.from({ length: pageCount }, (_x, i) => i)
      : rangeMode === 'current'
        ? [current]
        : parsePrintRange(customRange, pageCount)
  const rangeInvalid = rangeMode === 'custom' && selected === null

  const applyZoom = useCallback(() => {
    const pane = paneRef.current
    const host = hostRef.current
    const pageEl = host?.firstElementChild as HTMLElement | null
    if (!pane || !host || !pageEl) return
    host.style.zoom = '1'
    const w = pageEl.offsetWidth
    const h = pageEl.offsetHeight
    if (w > 0 && h > 0) {
      host.style.zoom = String(Math.min((pane.clientWidth - 36) / w, (pane.clientHeight - 36) / h))
    }
  }, [])

  useEffect(() => {
    const host = hostRef.current
    if (!host) return
    host.replaceChildren()
    const src = pvPages()[current]
    if (!src) return
    const clone = src.cloneNode(true) as HTMLElement
    clone.classList.remove('pv-print-skip')
    clone.querySelector('.pv-pageno')?.remove()
    host.appendChild(clone)
    applyZoom()
  }, [pageCount, current, applyZoom])

  useEffect(() => {
    const pane = paneRef.current
    if (!pane) return
    const ro = new ResizeObserver(applyZoom)
    ro.observe(pane)
    return () => ro.disconnect()
  }, [applyZoom, ready])

  const doPrint = async () => {
    const els = pvPages()
    if (!selected || selected.length === 0 || printing) return
    const sel = new Set(selected)
    setPrinting(true)

    els.forEach((el, i) => el.classList.toggle('pv-print-skip', !sel.has(i)))
    const scale = setPrintZoom('printer')
    try {
      const r = await window.desktop.print(
        scale,
        systemDialog ? { deviceName: null } : { deviceName, copies, collate, duplex },
        paperOfPreview(),
      )
      if (r.ok) {
        onClose()
        return
      }
      if (r.error) setStatus(t('appPrintFailed', { error: r.error }))

    } finally {
      clearPrintZoom()
      els.forEach((el) => el.classList.remove('pv-print-skip'))
      setPrinting(false)
    }
  }

  return (
    <div className="modal-backdrop as-v2-backdrop" onClick={onClose}>
      <div
        className="modal print-dialog as-v2-modal"
        role="dialog"
        aria-modal="true"
        onClick={(e) => e.stopPropagation()}
      >
        <h2>{t('appPrintTitle')}</h2>
        <div className="print-dialog-body">
          <div className="print-preview-pane">
            {ready ? (
              <>
                <div className="print-preview-page" ref={paneRef}>
                  <div className="print-preview-zoom" ref={hostRef} />
                </div>
                <div className="print-preview-nav">
                  <button
                    aria-label={t('appPrintPrevPage')}
                    title={t('appPrintPrevPage')}
                    disabled={current <= 0}
                    onClick={() => setPage(current - 1)}
                  >
                    ‹
                  </button>
                  <span>
                    {current + 1} / {pageCount}
                  </span>
                  <button
                    aria-label={t('appPrintNextPage')}
                    title={t('appPrintNextPage')}
                    disabled={current >= pageCount - 1}
                    onClick={() => setPage(current + 1)}
                  >
                    ›
                  </button>
                </div>
              </>
            ) : (
              <div className="print-preview-empty">{t('appPrintRendering')}</div>
            )}
          </div>
          <div className="print-options">
            <div className="print-section" role="group" aria-label={t('appPrintPrinter')}>
              <div className="print-section-title">{t('appPrintPrinter')}</div>
              <select
                className="print-select"
                aria-label={t('appPrintPrinter')}
                value={deviceName}
                onChange={(e) => setDeviceName(e.target.value)}
              >
                <option value={DEFAULT_PRINTER}>{t('appPrintDefaultPrinter')}</option>
                {printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.displayName}
                  </option>
                ))}
                <option value={SYSTEM_DIALOG}>{t('appPrintSystemDialog')}</option>
              </select>
              <label className="print-field">
                <span>{t('appPrintCopies')}</span>
                <input
                  type="number"
                  className="print-copies"
                  min={1}
                  max={999}
                  value={copies}
                  disabled={systemDialog}
                  onChange={(e) =>
                    setCopies(Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)))
                  }
                />
              </label>
              <label className="print-radio">
                <input
                  type="checkbox"
                  checked={collate}
                  disabled={systemDialog || copies < 2}
                  onChange={(e) => setCollate(e.target.checked)}
                />
                {t('appPrintCollate')}
              </label>
              <label className="print-field">
                <span>{t('appPrintDuplex')}</span>
                <select
                  className="print-select"
                  value={duplex}
                  disabled={systemDialog}
                  onChange={(e) => setDuplex(e.target.value as PrintDuplex)}
                >
                  {DUPLEX_MODES.map((m) => (
                    <option key={m} value={m}>
                      {t(
                        m === 'simplex'
                          ? 'appPrintDuplexOff'
                          : m === 'longEdge'
                            ? 'appPrintDuplexLong'
                            : 'appPrintDuplexShort',
                      )}
                    </option>
                  ))}
                </select>
              </label>
            </div>
            <div className="print-section" role="group" aria-label={t('appPrintRange')}>
              <div className="print-section-title">{t('appPrintRange')}</div>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'all'}
                  onChange={() => setRangeMode('all')}
                />
                {t('appPrintRangeAll')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'current'}
                  onChange={() => setRangeMode('current')}
                />
                {t('appPrintRangeCurrent')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'custom'}
                  onChange={() => setRangeMode('custom')}
                />
                {t('appPrintRangeCustom')}
              </label>
              <input
                type="text"
                className={`print-range-input ${rangeInvalid ? 'invalid' : ''}`}
                placeholder={t('appPrintRangeHint')}
                value={customRange}
                disabled={rangeMode !== 'custom'}
                onFocus={() => setRangeMode('custom')}
                onChange={(e) => setCustomRange(e.target.value)}
              />
            </div>
            <div className="print-page-count">
              {ready && selected && selected.length > 0
                ? t('appPrintPageCount', { n: selected.length })
                : ''}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button
            className="primary"
            disabled={!ready || !selected || selected.length === 0 || printing}
            onClick={() => void doPrint()}
          >
            {printing ? t('appPrintProgress') : t('appPrintTitle')}
          </button>
        </div>
      </div>
    </div>
  )
}
