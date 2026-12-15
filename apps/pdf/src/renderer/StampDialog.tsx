import { useEffect, useRef, useState } from 'react'
import type { CSSProperties, ReactElement } from 'react'
import { RibbonCheckbox } from '@neuprose/ui'
import { DEFAULT_HEADER_FOOTER, DEFAULT_WATERMARK } from './stamps'
import type { HeaderFooterConfig, WatermarkConfig } from './stamps'
import type { StampConfig } from './edit-state'
import type { TFunc } from './i18n/locale'
import { ColorPickerPopover } from './ColorPicker'
import { PdfModal } from './PdfModal'

export function StampDialog({
  t,
  initial,
  onCancel,
  onApply,
}: {
  t: TFunc
  initial: StampConfig | null
  onCancel: () => void
  onApply: (wm: WatermarkConfig | null, hf: HeaderFooterConfig | null) => void
}): ReactElement {
  const [tab, setTab] = useState<'watermark' | 'hf'>('watermark')
  const [wm, setWm] = useState<WatermarkConfig>(initial?.wm ?? DEFAULT_WATERMARK)
  const [hf, setHf] = useState<HeaderFooterConfig>(() =>
    initial ? initial.hf ?? { ...DEFAULT_HEADER_FOOTER, pageNumber: false } : DEFAULT_HEADER_FOOTER,
  )
  const [colorOpen, setColorOpen] = useState(false)
  const colorWrapRef = useRef<HTMLSpanElement>(null)

  useEffect(() => {
    if (!colorOpen) return
    const onDown = (event: MouseEvent): void => {
      if (!colorWrapRef.current?.contains(event.target as Node)) setColorOpen(false)
    }
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setColorOpen(false)
    }
    window.addEventListener('pointerdown', onDown, true)
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('pointerdown', onDown, true)
      window.removeEventListener('keydown', onKey)
    }
  }, [colorOpen])

  const hfUsed =
    hf.pageNumber ||
    [
      hf.headerLeft,
      hf.headerCenter,
      hf.headerRight,
      hf.footerLeft,
      hf.footerCenter,
      hf.footerRight,
    ].some((s) => s.trim())
  const canApply = wm.text.trim().length > 0 || hfUsed

  const field = (key: keyof HeaderFooterConfig, label: string): ReactElement => (
    <label className="pdf-field">
      <span>{label}</span>
      <input
        className="pdf-modal-input"
        value={String(hf[key])}
        onChange={(e) => setHf({ ...hf, [key]: e.target.value })}
      />
    </label>
  )

  return (
    <PdfModal
      size="md"
      title={t('stampTitle')}
      ariaLabel={t('stampTitle')}
      escapeEnabled={!colorOpen}
      onEscapeIntercept={() => setColorOpen(false)}
      onClose={onCancel}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            disabled={!canApply}
            onClick={() => onApply(wm.text.trim() ? wm : null, hfUsed ? hf : null)}
          >
            {t('ok')}
          </button>
        </>
      }
    >
      <div className="pdf-sign-tabs">
        <button
          type="button"
          className={`pdf-sign-tab${tab === 'watermark' ? ' active' : ''}`}
          onClick={() => setTab('watermark')}
        >
          {t('watermark')}
        </button>
        <button
          type="button"
          className={`pdf-sign-tab${tab === 'hf' ? ' active' : ''}`}
          onClick={() => setTab('hf')}
        >
          {t('headerFooter')}
        </button>
      </div>

      {tab === 'watermark' ? (
        <>
          <label className="pdf-field">
            <span>{t('watermarkText')}</span>
            <input
              className="pdf-modal-input"
              value={wm.text}
              placeholder={t('watermarkPlaceholder')}
              onChange={(e) => setWm({ ...wm, text: e.target.value })}
            />
          </label>
          <label className="pdf-field">
            <span>{t('watermarkAngle')}</span>
            <input
              type="range"
              min={-90}
              max={90}
              value={wm.angle}
              style={{ '--pdf-range-pct': `${((wm.angle + 90) / 180) * 100}%` } as CSSProperties}
              onChange={(e) => setWm({ ...wm, angle: Number(e.target.value) })}
            />
            <em>{wm.angle}°</em>
          </label>
          <label className="pdf-field">
            <span>{t('watermarkOpacity')}</span>
            <input
              type="range"
              min={5}
              max={100}
              value={Math.round(wm.opacity * 100)}
              style={
                {
                  '--pdf-range-pct': `${((Math.round(wm.opacity * 100) - 5) / 95) * 100}%`,
                } as CSSProperties
              }
              onChange={(e) => setWm({ ...wm, opacity: Number(e.target.value) / 100 })}
            />
            <em>{Math.round(wm.opacity * 100)}%</em>
          </label>
          <label className="pdf-field">
            <span>{t('watermarkSize')}</span>
            <input
              type="range"
              min={4}
              max={22}
              value={Math.round(wm.sizeRatio * 100)}
              style={
                {
                  '--pdf-range-pct': `${((Math.round(wm.sizeRatio * 100) - 4) / 18) * 100}%`,
                } as CSSProperties
              }
              onChange={(e) => setWm({ ...wm, sizeRatio: Number(e.target.value) / 100 })}
            />
            <em>{Math.round(wm.sizeRatio * 100)}%</em>
          </label>
          <div className="pdf-field">
            <span>{t('drawColor')}</span>
            <span ref={colorWrapRef} className="pdf-color-well-wrap">
              <button
                type="button"
                className="pdf-color-well"
                style={{ background: wm.color }}
                aria-label={t('drawColor')}
                aria-haspopup="dialog"
                aria-expanded={colorOpen}
                onClick={() => setColorOpen((v) => !v)}
              />
              {colorOpen && (
                <ColorPickerPopover
                  className="pdf-color-well-pop"
                  value={wm.color}
                  onPick={(hex) => setWm((prev) => ({ ...prev, color: hex }))}
                  onClose={() => setColorOpen(false)}
                />
              )}
            </span>
          </div>
          <div
            className="pdf-wm-preview"
            style={{ color: wm.color, opacity: Math.max(wm.opacity, 0.25) }}
          >
            <span
              style={{
                transform: `rotate(${-wm.angle}deg)`,
                fontSize: Math.round(wm.sizeRatio * 236),
              }}
            >
              {wm.text || t('watermarkPlaceholder')}
            </span>
          </div>
        </>
      ) : (
        <>
          <div className="pdf-field-grid">
            {field('headerLeft', t('hfHeaderLeft'))}
            {field('headerCenter', t('hfHeaderCenter'))}
            {field('headerRight', t('hfHeaderRight'))}
            {field('footerLeft', t('hfFooterLeft'))}
            {field('footerCenter', t('hfFooterCenter'))}
            {field('footerRight', t('hfFooterRight'))}
          </div>
          <RibbonCheckbox
            variant="form"
            checked={hf.pageNumber}
            onChange={(checked) => setHf({ ...hf, pageNumber: checked })}
            label={t('hfPageNumber')}
          />
          {hf.pageNumber && (
            <label className="pdf-field">
              <span>{t('hfStartAt')}</span>
              <input
                className="pdf-modal-input pdf-input-sm"
                type="number"
                min={1}
                value={hf.startAt}
                onChange={(e) =>
                  setHf({ ...hf, startAt: Math.max(1, Number(e.target.value) || 1) })
                }
              />
            </label>
          )}
          <div className="pdf-sign-hint">{t('hfTokenHint')}</div>
        </>
      )}
    </PdfModal>
  )
}
