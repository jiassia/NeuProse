import { Dropdown } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import { MEASUREMENT_UNITS, setMeasurementUnit, isMeasurementUnit } from '../units'
import { UNIT_NAME_KEYS, useMeasurementUnit } from '../use-measurement'
import { useModalKeys } from './modal-keys'

export function PreferencesDialog({ onClose }: { onClose: () => void }) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const unit = useMeasurementUnit()

  return (
    <div
      className="modal-backdrop as-v2-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div
        className="modal protect-dialog as-v2-modal"
        role="dialog"
        aria-modal="true"
        aria-label={t('appPrefsTitle')}
      >
        <h2>{t('appPrefsTitle')}</h2>
        <label className="fld prefs-field">
          <span>{t('appPrefsUnitsLabel')}</span>
          <Dropdown
            className="prefs-select"
            value={unit}
            ariaLabel={t('appPrefsUnitsLabel')}
            options={MEASUREMENT_UNITS.map((u) => ({ value: u, label: t(UNIT_NAME_KEYS[u]) }))}
            onPick={(v) => {
              if (isMeasurementUnit(v)) setMeasurementUnit(v)
            }}
          />
        </label>
        <div className="modal-actions">
          <button className="btn-primary" onClick={onClose}>
            {t('appClose')}
          </button>
        </div>
      </div>
    </div>
  )
}
