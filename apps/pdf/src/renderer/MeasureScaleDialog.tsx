import { useState } from 'react'
import { parseCalibration } from './measure'
import type { TFunc } from './i18n/locale'
import { PdfModal } from './PdfModal'

export function MeasureScaleDialog({
  t,
  drawnPts,
  onApply,
  onClose,
}: {
  t: TFunc

  drawnPts: number
  onApply: (unitsPerPt: number, unit: string) => void
  onClose: () => void
}): React.JSX.Element {
  const [value, setValue] = useState('')
  const [unit, setUnit] = useState('m')
  const [error, setError] = useState<string | null>(null)

  const apply = (): void => {
    const scale = parseCalibration(value, unit, drawnPts)
    if (!scale) {
      setError(t('measureScaleErr'))
      return
    }
    onApply(scale.unitsPerPt, scale.unit)
  }

  return (
    <PdfModal
      size="sm"
      title={t('measureScaleTitle')}
      description={t('measureScalePrompt')}
      onClose={onClose}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onClose}>
            {t('cancel')}
          </button>
          <button type="button" className="as-v2-btn is-primary" onClick={apply}>
            {t('measureScaleApply')}
          </button>
        </>
      }
    >
      <div className="pdf-field-stack">
        <label className="pdf-perm-row">
          <span>{t('measureScaleValue')}</span>
          <input
            type="number"
            className="pdf-modal-input"
            value={value}
            autoFocus
            step="any"
            min="0"
            onChange={(e) => {
              setValue(e.target.value)
              setError(null)
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') apply()
            }}
          />
        </label>
        <label className="pdf-perm-row">
          <span>{t('measureScaleUnit')}</span>
          <input
            type="text"
            className="pdf-modal-input"
            value={unit}
            maxLength={12}
            onChange={(e) => {
              setUnit(e.target.value)
              setError(null)
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') apply()
            }}
          />
        </label>
        {error && (
          <div className="pdf-cert-error" role="alert">
            {error}
          </div>
        )}
      </div>
    </PdfModal>
  )
}
