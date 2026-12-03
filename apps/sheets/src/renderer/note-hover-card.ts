import { SheetsNotePopupService } from '@univerjs/sheets-note-ui'

import type { NotePicture } from './note-pictures'
import type { UniverRuntime } from './univer-state'

export interface NotePopupCard {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly picture: NotePicture
}

export function installNotePopupCard(
  runtime: UniverRuntime,
  options: {

    readonly picturesAt: (sheetId: string, row: number, column: number) => NotePicture | undefined
    readonly onCard: (card: NotePopupCard | null) => void
  },
): { dispose(): void } {
  const service = runtime.univer.__getInjector().get(SheetsNotePopupService)
  const subscription = service.activePopup$.subscribe((popup) => {
    if (!popup) {
      options.onCard(null)
      return
    }
    const picture = options.picturesAt(popup.subUnitId, popup.row, popup.col)
    options.onCard(
      picture ? { sheetId: popup.subUnitId, row: popup.row, column: popup.col, picture } : null,
    )
  })
  return {
    dispose() {
      subscription.unsubscribe()
    },
  }
}
