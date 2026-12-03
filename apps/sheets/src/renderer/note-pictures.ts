import { useSyncExternalStore } from 'react'

import type { WorkbookFile } from '../shared/desktop-api'

type Listener = () => void

interface PaneState {
  readonly open: boolean
}

class NotePicturesPaneController {
  private state: PaneState = { open: false }
  private listeners = new Set<Listener>()

  subscribe = (listener: Listener): (() => void) => {
    this.listeners.add(listener)
    return () => void this.listeners.delete(listener)
  }

  getState = (): PaneState => this.state

  toggle(): void {
    this.set({ open: !this.state.open })
  }

  close(): void {
    this.set({ open: false })
  }

  private set(state: PaneState): void {
    this.state = state
    for (const listener of this.listeners) listener()
  }
}

export const notePicturesPane = new NotePicturesPaneController()

export function useNotePicturesPaneOpen(): boolean {
  return useSyncExternalStore(notePicturesPane.subscribe, notePicturesPane.getState).open
}

export interface NotePicture {
  readonly sheetId: string
  readonly sheetName: string
  readonly row: number
  readonly column: number
  readonly author: string
  readonly text: string

  readonly imageId?: string

  readonly dataUrl?: string
}

export interface PendingNotePicture {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly dataUrl: string | null
}

export function collectNotePictures(
  file: WorkbookFile | null,
  pending: readonly PendingNotePicture[] = [],
): NotePicture[] {
  const pictures: NotePicture[] = []
  const byCell = new Map<string, PendingNotePicture>()
  for (const entry of pending) {
    byCell.set(`${entry.sheetId}:${entry.row}:${entry.column}`, entry)
  }
  const covered = new Set<string>()
  for (const sheet of file?.sheets ?? []) {
    for (const comment of sheet.comments ?? []) {
      const key = `${sheet.id}:${comment.row}:${comment.column}`
      const entry = byCell.get(key)

      if (entry?.dataUrl === null) {
        covered.add(key)
        continue
      }
      if (entry) {
        covered.add(key)
        pictures.push({
          sheetId: sheet.id,
          sheetName: sheet.name,
          row: comment.row,
          column: comment.column,
          author: comment.author,
          text: comment.text,
          dataUrl: entry.dataUrl ?? undefined,
        })
        continue
      }
      if (!comment.image) continue
      pictures.push({
        sheetId: sheet.id,
        sheetName: sheet.name,
        row: comment.row,
        column: comment.column,
        author: comment.author,
        text: comment.text,
        imageId: comment.image.id,
      })
    }
  }

  for (const entry of pending) {
    if (!entry.dataUrl) continue
    const key = `${entry.sheetId}:${entry.row}:${entry.column}`
    if (covered.has(key)) continue
    const sheet = file?.sheets?.find((candidate) => candidate.id === entry.sheetId)
    pictures.push({
      sheetId: entry.sheetId,
      sheetName: sheet?.name ?? entry.sheetId,
      row: entry.row,
      column: entry.column,
      author: '',
      text: '',
      dataUrl: entry.dataUrl,
    })
  }
  return pictures
}
