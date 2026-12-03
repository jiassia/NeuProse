import React, { useMemo, useState } from 'react'
import { latexToOmml, ommlToMathML } from '@neuprose/docx-engine/math'
import { useModalDialog } from './modal-dialog'
import { Dropdown } from '@neuprose/ui'
import type { LinkTargetOp } from '../../shared/ipc'
import { EQUATION_GALLERY } from '../insert-presets'
import { useI18n } from '../i18n/locale'

interface LinkDialogProps {

  initial: LinkTargetOp | null

  slideCount: number
  currentSlide: number
  onApply: (target: LinkTargetOp | null) => void
  onClose: () => void
}

export function LinkDialog({
  initial,
  slideCount,
  currentSlide,
  onApply,
  onClose,
}: LinkDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [mode, setMode] = useState<'url' | 'slide'>(initial?.kind === 'slide' ? 'slide' : 'url')
  const [url, setUrl] = useState(initial?.kind === 'url' ? initial.url : 'https://')
  const [slideIndex, setSlideIndex] = useState(
    initial?.kind === 'slide' ? initial.slideIndex : (currentSlide + 1) % Math.max(slideCount, 1),
  )

  const apply = () => {
    if (mode === 'url') {
      const trimmed = url.trim()
      if (!trimmed || trimmed === 'https://') return
      onApply({ kind: 'url', url: trimmed })
    } else {
      onApply({ kind: 'slide', slideIndex })
    }
  }

  return (

    <div className="modal-backdrop as-v2-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal as-v2-modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId} className="as-v2-modal-title">
          {t('ribbonDlgHyperlink')}
        </h2>
        <div className="dlg-radio-row">
          <label className="dlg-radio">
            <input type="radio" checked={mode === 'url'} onChange={() => setMode('url')} />
            {t('ribbonDlgWebAddress')}
          </label>
          <label className="dlg-radio">
            <input type="radio" checked={mode === 'slide'} onChange={() => setMode('slide')} />
            {t('ribbonDlgPlaceInDoc')}
          </label>
        </div>
        {mode === 'url' ? (
          <label>
            {t('ribbonDlgAddress')}
            <input
              type="text"
              value={url}
              autoFocus
              onChange={(e) => setUrl(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && apply()}
              placeholder="https://example.com"
            />
          </label>
        ) : (
          <label>
            {t('ribbonDlgGoTo')}
            <Dropdown
              value={String(slideIndex)}
              ariaLabel={t('ribbonDlgGoTo')}
              options={Array.from({ length: slideCount }, (_, i) => ({
                value: String(i),
                label:
                  t('ribbonSlideN', { n: i + 1 }) +
                  (i === currentSlide ? t('ribbonCurrentSlideSuffix') : ''),
              }))}
              onPick={(v) => setSlideIndex(Number(v))}
            />
          </label>
        )}
        <div className="modal-actions as-v2-modal-footer">
          {initial && (
            <button className="dlg-danger as-v2-btn is-danger" onClick={() => onApply(null)}>
              {t('ribbonRemoveLink')}
            </button>
          )}
          <button className="as-v2-btn" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button className="primary as-v2-btn is-primary" onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

interface HeaderFooterDialogProps {
  onApply: (opts: {
    footer: string | null
    slideNum: boolean
    date: string | null
    dateAuto: boolean
  }) => void
  onClose: () => void

  initial: { footer: string | null; slideNum: boolean; date: string | null }
}

export function HeaderFooterDialog({ initial, onApply, onClose }: HeaderFooterDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [dateOn, setDateOn] = useState(!!initial.date)
  const [dateAuto, setDateAuto] = useState(true)
  const [dateText, setDateText] = useState(initial.date ?? new Date().toLocaleDateString())
  const [numOn, setNumOn] = useState(initial.slideNum)
  const [footerOn, setFooterOn] = useState(!!initial.footer)
  const [footerText, setFooterText] = useState(initial.footer ?? '')

  return (
    <div className="modal-backdrop as-v2-backdrop" onClick={onClose}>
      <div className="modal as-v2-modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId} className="as-v2-modal-title">
          {t('ribbonDlgHeaderFooter')}
        </h2>
        <label className="dlg-check">
          <input type="checkbox" checked={dateOn} onChange={(e) => setDateOn(e.target.checked)} />
          {t('ribbonDlgDateTime')}
        </label>
        {dateOn && (
          <div className="dlg-indent">
            <label className="dlg-check">
              <input
                type="checkbox"
                checked={dateAuto}
                onChange={(e) => setDateAuto(e.target.checked)}
              />
              {t('ribbonDlgAutoUpdate')}
            </label>
            <input
              type="text"
              value={dateText}
              onChange={(e) => setDateText(e.target.value)}
              placeholder={t('ribbonDlgDateExample')}
            />
          </div>
        )}
        <label className="dlg-check">
          <input type="checkbox" checked={numOn} onChange={(e) => setNumOn(e.target.checked)} />
          {t('ribbonDlgSlideNum')}
        </label>
        <label className="dlg-check">
          <input
            type="checkbox"
            checked={footerOn}
            onChange={(e) => setFooterOn(e.target.checked)}
          />
          {t('ribbonDlgFooter')}
        </label>
        {footerOn && (
          <div className="dlg-indent">
            <input
              type="text"
              value={footerText}
              autoFocus
              onChange={(e) => setFooterText(e.target.value)}
              placeholder={t('ribbonDlgFooterPlaceholder')}
            />
          </div>
        )}
        <div className="modal-actions as-v2-modal-footer">
          <button className="as-v2-btn" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            className="primary as-v2-btn is-primary"
            onClick={() =>
              onApply({
                footer: footerOn && footerText.trim() ? footerText.trim() : null,
                slideNum: numOn,
                date: dateOn && dateText.trim() ? dateText.trim() : null,
                dateAuto,
              })
            }
          >
            {t('ribbonApplyToAllBtn')}
          </button>
        </div>
      </div>
    </div>
  )
}

interface EquationDialogProps {
  onInsert: (text: string) => void | Promise<void>
  onClose: () => void
  initialValue?: string
  editing?: boolean
  equationCount?: number
  equationIndex?: number
  onEquationIndexChange?: (index: number) => void
}

function equationPreview(latex: string): { mathml: string; error: string } {
  if (!latex.trim()) return { mathml: '', error: '' }
  try {
    if (latex.length > 200000) throw new Error('LaTeX source exceeds the supported size.')
    const mathml = ommlToMathML(
      `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${latexToOmml(latex)}</m:oMath>`,
    )
    if (!mathml) throw new Error('The formula has no supported mathematical representation.')
    return { mathml, error: '' }
  } catch (error) {
    return { mathml: '', error: error instanceof Error ? error.message : String(error) }
  }
}

export function EquationDialog({
  onInsert,
  onClose,
  initialValue = '',
  editing = false,
  equationCount = 1,
  equationIndex = 0,
  onEquationIndexChange,
}: EquationDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [text, setText] = useState(initialValue)
  const [saving, setSaving] = useState(false)
  const [saveError, setSaveError] = useState('')
  const preview = useMemo(() => equationPreview(text), [text])
  const submit = async () => {
    if (!text.trim() || preview.error || saving) return
    setSaving(true)
    setSaveError('')
    try {
      await onInsert(text.trim())
    } catch (error) {
      setSaveError(error instanceof Error ? error.message : String(error))
    } finally {
      setSaving(false)
    }
  }

  return (
    <div className="modal-backdrop as-v2-backdrop" onClick={onClose}>
      <div
        className="modal modal-wide as-v2-modal as-v2-modal--md"
        style={{
          maxWidth: 'calc(100vw - 48px)',
          maxHeight: 'calc(100vh - 48px)',
          overflow: 'auto',
        }}
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId} className="as-v2-modal-title">
          {editing ? 'LaTeX' : t('ribbonDlgInsertEquation')}
        </h2>
        {equationCount > 1 && (
          <label>
            LaTeX
            <select
              value={equationIndex}
              disabled={saving}
              onChange={(e) => onEquationIndexChange?.(Number(e.target.value))}
            >
              {Array.from({ length: equationCount }, (_, index) => (
                <option key={index} value={index}>
                  {index + 1} / {equationCount}
                </option>
              ))}
            </select>
          </label>
        )}
        <div
          className="eq-gallery"
          style={{
            maxHeight: 240,
            overflow: 'auto',
            gridTemplateColumns: 'minmax(0, 1fr) minmax(0, 1fr)',
          }}
        >
          {EQUATION_GALLERY.map((eq) => (
            <button
              key={eq.text}
              className="eq-item"
              style={{ minWidth: 0, overflow: 'auto' }}
              data-tip={eq.label}
              disabled={saving}
              onClick={(event) => {
                if (event.detail > 1) return
                setText(eq.text)
                setSaveError('')
              }}
            >
              <span
                className="eq-preview"
                dangerouslySetInnerHTML={{ __html: equationPreview(eq.text).mathml }}
              />
              <span className="eq-label">{eq.label}</span>
            </button>
          ))}
        </div>
        <label>
          LaTeX
          <textarea
            style={{
              display: 'block',
              boxSizing: 'border-box',
              width: '100%',
              marginTop: 4,
              padding: 10,
              border: '1px solid var(--border-strong)',
              borderRadius: 'var(--as-radius-compact)',
              background: 'var(--surface)',
              color: 'var(--text)',
              resize: 'vertical',
              fontFamily: 'Consolas, monospace',
              fontSize: 'var(--as-text-compact)',
            }}
            value={text}
            rows={3}
            disabled={saving}
            spellCheck={false}
            onChange={(e) => {
              setText(e.target.value)
              setSaveError('')
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
                e.preventDefault()
                void submit()
              }
            }}
            placeholder={String.raw`\frac{x_i^2}{y}`}
          />
        </label>
        {preview.mathml && (
          <div
            className="eq-source-preview"
            data-equation-preview="mathml"
            style={{
              minHeight: 90,
              overflow: 'auto',
              padding: 16,
              fontSize: 28,
              fontFamily: 'Cambria Math, STIX Two Math, math, serif',
            }}
            dangerouslySetInnerHTML={{ __html: preview.mathml }}
          />
        )}
        {(preview.error || saveError) && <p role="alert">{saveError || preview.error}</p>}
        <div className="modal-actions as-v2-modal-footer">
          <button className="as-v2-btn" disabled={saving} onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            className="primary as-v2-btn is-primary"
            disabled={!text.trim() || !!preview.error || saving}
            onClick={() => void submit()}
          >
            {editing ? t('ribbonOk') : t('ribbonInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}

const MAX_TABLE_SIDE = 50

export function TableInsertDialog({
  onInsert,
  onClose,
}: {
  onInsert: (rows: number, cols: number) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [cols, setCols] = useState(5)
  const [rows, setRows] = useState(2)

  const insert = () => onInsert(rows, cols)

  const countInput = (label: string, value: number, set: (v: number) => void, focus = false) => (
    <label>
      {label}
      <input
        type="number"
        min={1}
        max={MAX_TABLE_SIDE}
        value={value}
        autoFocus={focus}
        onChange={(e) => {
          const v = Math.round(Number(e.target.value))
          set(Number.isFinite(v) ? Math.min(MAX_TABLE_SIDE, Math.max(1, v)) : 1)
        }}
        onKeyDown={(e) => e.key === 'Enter' && insert()}
      />
    </label>
  )

  return (
    <div className="modal-backdrop as-v2-backdrop" onClick={onClose}>
      <div className="modal as-v2-modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId} className="as-v2-modal-title">
          {t('ribbonTableInsertDialog')}
        </h2>
        <div className="dlg-two-col">
          {countInput(t('ribbonTableColsLabel'), cols, setCols, true)}
          {countInput(t('ribbonTableRowsLabel'), rows, setRows)}
        </div>
        <div className="modal-actions as-v2-modal-footer">
          <button className="as-v2-btn" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button className="primary as-v2-btn is-primary" onClick={insert}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
