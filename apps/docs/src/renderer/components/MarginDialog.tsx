import { useEffect, useRef, useState } from 'react'
import { Dropdown } from '@neuprose/ui'
import { useI18n, type StringKey } from '../i18n/locale'
import { useModalKeys } from './modal-keys'
import { LengthInput } from './LengthInput'

export interface PageMargins {
  top: number
  right: number
  bottom: number
  left: number
}

const MIN_BODY_TWIPS = 1440

export const marginsFitPage = (
  margins: PageMargins,
  pageWidth: number,
  pageHeight: number,
): boolean =>
  margins.left + margins.right <= pageWidth - MIN_BODY_TWIPS &&
  margins.top + margins.bottom <= pageHeight - MIN_BODY_TWIPS

type Side = 'top' | 'bottom' | 'left' | 'right'

const SIDES: Array<[Side, StringKey]> = [
  ['top', 'ribbonMarginTop'],
  ['bottom', 'ribbonMarginBottom'],
  ['left', 'ribbonMarginLeft'],
  ['right', 'ribbonMarginRight'],
]

export function MarginDialog({
  margins,
  mirror: initialMirror,
  pageWidth,
  pageHeight,
  onApply,
  onClose,
}: {
  margins: PageMargins

  mirror: boolean
  pageWidth: number
  pageHeight: number
  onApply: (next: PageMargins, mirror: boolean) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [next, setNext] = useState<PageMargins>(margins)
  const [mirror, setMirror] = useState(initialMirror)

  const [submitTick, setSubmitTick] = useState(0)
  const modalKeys = useModalKeys(onClose)
  const tooLarge = !marginsFitPage(next, pageWidth, pageHeight)

  const submit = () => {
    if (tooLarge) return
    onApply(next, mirror)
    onClose()
  }
  const submitRef = useRef(submit)
  submitRef.current = submit
  useEffect(() => {
    if (submitTick) submitRef.current()
  }, [submitTick])

  const sideLabel = (side: Side, labelKey: StringKey): string => {
    if (!mirror) return t(labelKey)
    return t(
      side === 'left' ? 'ribbonMarginInside' : side === 'right' ? 'ribbonMarginOutside' : labelKey,
    )
  }
  const field = ([side, labelKey]: [Side, StringKey]) => (
    <label key={side}>
      {sideLabel(side, labelKey)}
      <LengthInput
        value={next[side]}
        min={0}
        max={side === 'left' || side === 'right' ? pageWidth : pageHeight}
        ariaLabel={sideLabel(side, labelKey)}
        live
        onCommit={(twips) => setNext((m) => ({ ...m, [side]: twips ?? 0 }))}
        onEnter={() => setSubmitTick((n) => n + 1)}
      />
    </label>
  )

  return (
    <div
      className="modal-backdrop as-v2-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal as-v2-modal" role="dialog" aria-modal="true">
        <h2>{t('ribbonMarginDialogTitle')}</h2>
        <div className="modal-row margin-row">{SIDES.slice(0, 2).map(field)}</div>
        <div className="modal-row margin-row">{SIDES.slice(2).map(field)}</div>
        <div className="modal-row margin-row">
          <label>
            {t('ribbonMarginPages')}
            <Dropdown
              value={mirror ? 'mirror' : 'normal'}
              ariaLabel={t('ribbonMarginPages')}
              options={[
                { value: 'normal', label: t('ribbonMarginPagesNormal') },
                { value: 'mirror', label: t('ribbonMarginPagesMirror') },
              ]}
              onPick={(v) => setMirror(v === 'mirror')}
            />
          </label>
        </div>
        {tooLarge && <div className="modal-error">{t('ribbonMarginTooLarge')}</div>}
        <div className="modal-actions">
          <button className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button className="btn-primary" disabled={tooLarge} onClick={submit}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
