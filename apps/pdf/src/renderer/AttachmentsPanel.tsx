import { V2Icon } from '@neuprose/ui'
import type { TFunc } from './i18n/locale'

export interface AttachmentRow {
  name: string
  bytes: number

  saved: boolean

  removing?: boolean
}

export function humanBytes(n: number): string {
  if (n < 1024) return `${n} B`
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`
  return `${(n / (1024 * 1024)).toFixed(1)} MB`
}

export function AttachmentsPanel({
  t,
  rows,
  onAdd,
  onExport,
  onToggleRemove,
}: {
  t: TFunc
  rows: AttachmentRow[]
  onAdd: () => void
  onExport: (row: AttachmentRow) => void
  onToggleRemove: (row: AttachmentRow) => void
}): React.JSX.Element {
  return (
    <div className="pdf-attachments">
      <button
        type="button"
        className="as-v2-btn is-primary as-v2-btn--sm pdf-attachments-add"
        onClick={onAdd}
      >
        <V2Icon name="paperclip" size={14} />
        <span>{t('attachmentsAdd')}</span>
      </button>
      {rows.length === 0 && (
        <div className="pdf-outline-empty" role="status">
          {t('attachmentsEmpty')}
        </div>
      )}
      <ul className="pdf-attachments-list">
        {rows.map((row) => (
          <li
            key={row.name}
            className={row.removing ? 'pdf-attachment removing' : 'pdf-attachment'}
          >
            <div className="pdf-attachment-name" title={row.name}>
              {row.name}
              {!row.saved && (
                <span className="pdf-attachment-tag">{t('attachmentsPendingAdd')}</span>
              )}
              {row.removing && (
                <span className="pdf-attachment-tag">{t('attachmentsPendingRemove')}</span>
              )}
            </div>
            <div className="pdf-attachment-size">{humanBytes(row.bytes)}</div>
            {!row.removing && (
              <button
                type="button"
                className="rb-icon"
                aria-label={t('attachmentsExport')}
                data-tip={t('attachmentsExport')}
                disabled={!row.saved}
                onClick={() => onExport(row)}
              >
                <V2Icon name="download" size={14} />
              </button>
            )}
            <button
              type="button"
              className="rb-icon"
              aria-label={row.removing ? t('attachmentsKeep') : t('attachmentsRemove')}
              data-tip={row.removing ? t('attachmentsKeep') : t('attachmentsRemove')}
              onClick={() => onToggleRemove(row)}
            >
              <V2Icon name={row.removing ? 'restore' : 'close'} size={14} />
            </button>
          </li>
        ))}
      </ul>
    </div>
  )
}
