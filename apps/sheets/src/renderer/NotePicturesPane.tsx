import { useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react'
import { V2Icon } from '@neuprose/ui'

import { formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'

import type { WorkbookFile } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import type { NotePopupCard } from './note-hover-card'
import {
  collectNotePictures,
  notePicturesPane,
  type NotePicture,
  type PendingNotePicture,
} from './note-pictures'
import { useWorkbookMediaUrl } from './workbook-media'
import { revealCellBelowFreeze } from './univer-sync'
import type { UniverRuntime } from './univer-state'

function FilePicture({
  sessionId,
  imageId,
}: {
  readonly sessionId: string
  readonly imageId: string
}) {
  const { t } = useI18n()
  const { url, unavailable } = useWorkbookMediaUrl(sessionId, imageId)
  if (url) return <img className="np-image" src={url} alt="" />
  if (unavailable) return <p className="np-image-missing">{t('appNotePictureUnavailable')}</p>
  return null
}

function Picture({
  sessionId,
  picture,
}: {
  readonly sessionId: string | undefined
  readonly picture: NotePicture
}) {

  if (picture.dataUrl) return <img className="np-image" src={picture.dataUrl} alt="" />
  if (!picture.imageId || sessionId === undefined) return null
  return <FilePicture sessionId={sessionId} imageId={picture.imageId} />
}

function Card({
  picture,
  sessionId,
  onJump,
  onRemove,
}: {
  readonly picture: NotePicture
  readonly sessionId: string
  readonly onJump: (sheetId: string, row: number, column: number) => void
  readonly onRemove: (sheetId: string, row: number, column: number) => void
}) {
  const { t } = useI18n()
  return (
    <article className="np-card">
      <header>
        <button
          type="button"
          className="np-cell"
          onClick={() => onJump(picture.sheetId, picture.row, picture.column)}
          title={picture.sheetName}
        >
          {picture.sheetName}!{formatAddress(picture.row, picture.column)}
        </button>
        {picture.author && <span className="np-author">{picture.author}</span>}
        <button
          type="button"
          className="np-remove"
          aria-label={t('appNotePictureRemove')}
          title={t('appNotePictureRemove')}
          onClick={() => onRemove(picture.sheetId, picture.row, picture.column)}
        >
          <V2Icon name="close" size={14} />
        </button>
      </header>
      <Picture sessionId={sessionId} picture={picture} />
      {picture.text && <p className="np-text">{picture.text}</p>}
    </article>
  )
}

export function NotePicturesPane({
  file,
  pending,
  onRemove,
  getRuntime,
}: {
  readonly file: WorkbookFile | null
  readonly pending: readonly PendingNotePicture[]
  readonly onRemove: (sheetId: string, row: number, column: number) => void
  readonly getRuntime: () => UniverRuntime | null
}): React.JSX.Element | null {
  const { t } = useI18n()
  const pane = useSyncExternalStore(notePicturesPane.subscribe, notePicturesPane.getState)
  const pictures = collectNotePictures(file, pending)
  if (!pane.open) return null

  const sessionId = file?.sessionId
  const jump = (sheetId: string, row: number, column: number): void => {
    const workbook = getRuntime()?.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(sheetId)
    if (!workbook || !sheet) return
    if (sheet.getSheetId() !== workbook.getActiveSheet()?.getSheetId())
      workbook.setActiveSheet(sheet)
    sheet.getRange(row, column, 1, 1).activate()
    void revealCellBelowFreeze(sheet, row, column)
  }

  return (
    <aside className="note-pictures-pane" aria-label={t('appNotePicturesPaneTitle')}>
      <header>
        <span>{t('appNotePicturesPaneTitle')}</span>
        <button
          type="button"
          className="np-close"
          aria-label={t('appNotePicturesClose')}
          onClick={() => notePicturesPane.close()}
        >
          <V2Icon name="close" size={14} />
        </button>
      </header>
      <div className="np-list">
        {sessionId === undefined || pictures.length === 0 ? (
          <p className="np-empty">{t('appNotePicturesNone')}</p>
        ) : (
          pictures.map((picture) => (
            <Card
              key={`${picture.sheetId}:${picture.row}:${picture.column}`}
              picture={picture}
              sessionId={sessionId}
              onJump={jump}
              onRemove={onRemove}
            />
          ))
        )}
      </div>
    </aside>
  )
}

export function NotePictureHoverCard({
  card,
  sessionId,
  onRemove,
}: {
  readonly card: NotePopupCard | null
  readonly sessionId: string | undefined
  readonly onRemove: (sheetId: string, row: number, column: number) => void
}): React.JSX.Element | null {
  const { t } = useI18n()
  const ref = useRef<HTMLDivElement | null>(null)
  const [held, setHeld] = useState<NotePopupCard | null>(null)
  const [inside, setInside] = useState(false)
  const key = card ? `${card.sheetId}:${card.row}:${card.column}` : ''

  useEffect(() => {
    if (card) setHeld(card)
  }, [card])
  const shown = card ?? (inside ? held : null)

  useLayoutEffect(() => {
    const el = ref.current
    if (!el || !card) return
    const place = (): void => {

      const scoped = document.querySelectorAll('#univer-container [data-u-comp="cell-popup"]')
      const popups =
        scoped.length > 0 ? scoped : document.querySelectorAll('[data-u-comp="cell-popup"]')
      const popup = popups[popups.length - 1]
      if (!popup) return
      const rect = popup.getBoundingClientRect()
      const width = el.offsetWidth || 260
      const left = Math.max(8, Math.min(rect.left, window.innerWidth - width - 8))
      const top = Math.min(rect.bottom + 6, Math.max(8, window.innerHeight - 120))
      el.style.left = `${left}px`
      el.style.top = `${top}px`

      if (el.getBoundingClientRect().bottom > window.innerHeight - 8) {
        el.style.top = `${Math.max(8, rect.top - el.offsetHeight - 6)}px`
      }
    }
    place()

    const timer = window.setTimeout(place, 150)
    return () => window.clearTimeout(timer)
  }, [key, card])

  if (!shown) return null
  const { picture } = shown
  return (
    <div
      ref={ref}
      className="note-hover-card"
      role="tooltip"
      onPointerEnter={() => setInside(true)}
      onPointerLeave={() => {
        setInside(false)
        if (!card) setHeld(null)
      }}
    >
      <header>
        {picture.author && <span className="np-author">{picture.author}</span>}
        <button
          type="button"
          className="np-remove"
          aria-label={t('appNotePictureRemove')}
          title={t('appNotePictureRemove')}
          onClick={() => onRemove(shown.sheetId, shown.row, shown.column)}
        >
          <V2Icon name="close" size={14} />
        </button>
      </header>
      <Picture sessionId={sessionId} picture={picture} />
      {picture.text && <p className="np-text">{picture.text}</p>}
    </div>
  )
}
