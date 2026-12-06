import { useState } from 'react'
import { Dropdown } from '@neuprose/ui'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { EMU_PER_UNIT, emuToLength, lengthToEmu, type SizeUnit } from '../slide-size'

const UNITS = Object.keys(EMU_PER_UNIT) as SizeUnit[]

export function SlideSizeDialog({
  initial,
  defaultUnit,
  onApply,
  onClose,
}: {
  initial: { cx: number; cy: number }
  defaultUnit: SizeUnit
  onApply: (cx: number, cy: number) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [unit, setUnit] = useState<SizeUnit>(defaultUnit)

  const field = (emu: number) => ({
    text: emuToLength(emu, defaultUnit),
    emu: emu as number | null,
  })
  const [width, setWidth] = useState(() => field(initial.cx))
  const [height, setHeight] = useState(() => field(initial.cy))
  const toEmu = (f: { text: string; emu: number | null }) => f.emu ?? lengthToEmu(f.text, unit)
  const cx = toEmu(width)
  const cy = toEmu(height)

  const apply = () => {
    if (cx !== null && cy !== null) onApply(cx, cy)
  }

  const changeUnit = (next: SizeUnit) => {
    const convert = (f: { text: string; emu: number | null }) => {
      const emu = toEmu(f)
      return emu === null ? f : { text: emuToLength(emu, next), emu }
    }
    setWidth(convert(width))
    setHeight(convert(height))
    setUnit(next)
  }

  const lengthInput = (
    label: string,
    value: { text: string; emu: number | null },
    set: (v: { text: string; emu: number | null }) => void,
    focus = false,
  ) => (
    <label>
      {label}
      <input
        type="text"
        inputMode="decimal"
        value={value.text}
        autoFocus={focus}
        aria-invalid={toEmu(value) === null}
        onChange={(e) => set({ text: e.target.value, emu: null })}
        onKeyDown={(e) => e.key === 'Enter' && apply()}
      />
    </label>
  )

  return (
    <div className="modal-backdrop as-v2-backdrop" onClick={onClose}>
      <div className="modal as-v2-modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId} className="as-v2-modal-title">
          {t('ribbonSlideSizeCustomTitle')}
        </h2>
        <div className="dlg-two-col">
          {lengthInput(t('ribbonSlideSizeWidth'), width, setWidth, true)}
          {lengthInput(t('ribbonSlideSizeHeight'), height, setHeight)}
        </div>
        <label>
          {t('ribbonSlideSizeUnits')}
          <Dropdown
            ariaLabel={t('ribbonSlideSizeUnits')}
            value={unit}
            options={UNITS.map((u) => ({ value: u, label: u }))}
            onPick={changeUnit}
          />
        </label>
        {(cx === null || cy === null) && (
          <p className="dlg-note" role="alert">
            {t('ribbonSlideSizeRange')}
          </p>
        )}
        <div className="modal-actions as-v2-modal-footer">
          <button className="as-v2-btn" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button
            className="primary as-v2-btn is-primary"
            disabled={cx === null || cy === null}
            onClick={apply}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
