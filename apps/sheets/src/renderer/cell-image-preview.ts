import { isGridKeyTarget } from './clear-selection-keyboard'
import type { PictureAnchor } from './picture-paste'

export interface CellImagePreviewHost {

  isCellEditing(): boolean

  cellAtPoint(clientX: number, clientY: number): PictureAnchor | null

  openPreview(row: number, column: number): boolean
}

export function installCellImagePreview(
  gridHost: HTMLElement,
  host: CellImagePreviewHost,
): () => void {
  const onDoubleClick = (event: MouseEvent): void => {
    if (event.defaultPrevented || event.button !== 0) return
    if (host.isCellEditing() || !isGridKeyTarget(event.target)) return
    const cell = host.cellAtPoint(event.clientX, event.clientY)
    if (!cell || !host.openPreview(cell.row, cell.column)) return

    event.preventDefault()
    event.stopImmediatePropagation()
  }
  gridHost.addEventListener('dblclick', onDoubleClick, true)
  return () => gridHost.removeEventListener('dblclick', onDoubleClick, true)
}
