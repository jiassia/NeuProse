import { V2Icon } from '@neuprose/ui'
import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

export interface SlicerMember {

  readonly member: number

  readonly x: number
  readonly label: string
}

export interface SlicerUiState {
  readonly id: string
  readonly sheetId: string

  readonly pivotPath: string

  readonly field: number
  readonly fieldName: string

  readonly caption?: string
  readonly members: readonly SlicerMember[]

  readonly selected: readonly number[]

  readonly name?: string
  readonly partPath?: string
  readonly cachePath?: string
  readonly cacheName?: string
}

export function SlicerFieldPicker({
  fields,
  onPick,
  onClose,
}: {
  readonly fields: readonly { readonly field: number; readonly name: string }[]

  readonly onPick: (field: number) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog slicer-picker"
        role="dialog"
        {...modal}
        aria-label={t('dlgSlicerInsertTitle')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('dlgSlicerInsertTitle')}</header>
        <p className="dialog-note">{t('dlgSlicerPickNote')}</p>
        <div className="slicer-picker-fields">
          {fields.map((entry) => (
            <button
              key={entry.field}
              className="slicer-picker-field"
              onClick={() => {
                if (onPick(entry.field) === null) onClose()
              }}
            >
              {entry.name}
            </button>
          ))}
        </div>
        <div className="dialog-actions">
          <button className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
        </div>
      </div>
    </div>
  )
}

export function SlicerPanels({
  slicers,
  onToggle,
  onSelectAll,
  onRemove,
}: {
  readonly slicers: readonly SlicerUiState[]
  readonly onToggle: (slicerId: string, member: number) => void
  readonly onSelectAll: (slicerId: string) => void
  readonly onRemove: (slicerId: string) => void
}): React.JSX.Element | null {
  const { t } = useI18n()
  if (slicers.length === 0) return null
  return (
    <div className="slicer-stack">
      {slicers.map((slicer) => {
        const selected = new Set(slicer.selected)
        const filtered = selected.size < slicer.members.length
        return (
          <section
            key={slicer.id}
            className="slicer-panel"
            aria-label={t('dlgSlicerAria', { name: slicer.fieldName })}
          >
            <header>
              <span className="slicer-title" data-tip={slicer.pivotPath}>
                {slicer.fieldName}
              </span>
              <button
                className="slicer-clear"
                data-tip={t('dlgSlicerClear')}
                aria-label={t('dlgSlicerClear')}
                disabled={!filtered}
                onClick={() => onSelectAll(slicer.id)}
              >
                <V2Icon name="clear-format" size={13} />
              </button>
              <button
                className="slicer-close"
                data-tip={t('dlgSlicerRemove')}
                aria-label={t('dlgSlicerRemove')}
                onClick={() => onRemove(slicer.id)}
              >
                <V2Icon name="close" size={13} />
              </button>
            </header>
            <div className="slicer-members">
              {slicer.members.map((entry) => (
                <button
                  key={entry.member}
                  className={
                    selected.has(entry.member) ? 'slicer-member selected' : 'slicer-member'
                  }
                  onClick={() => onToggle(slicer.id, entry.member)}
                >
                  {entry.label}
                </button>
              ))}
            </div>
          </section>
        )
      })}
    </div>
  )
}
