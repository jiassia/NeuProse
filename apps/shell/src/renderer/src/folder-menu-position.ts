export interface FolderMenuAnchor {

  x: number

  y: number

  above: number

  align?: 'start' | 'end'
}

export interface FolderMenuSize {
  width: number
  height: number
}

export interface FolderMenuViewport {
  width: number
  height: number
}

export interface FolderMenuPosition {
  left: number
  top: number
}

export const FOLDER_MENU_MARGIN = 8

function clamp(value: number, min: number, max: number): number {
  return Math.min(Math.max(value, min), Math.max(min, max))
}

export function placeFolderMenu(
  anchor: FolderMenuAnchor,
  menu: FolderMenuSize,
  viewport: FolderMenuViewport,
  margin: number = FOLDER_MENU_MARGIN,
): FolderMenuPosition {
  const preferredLeft = anchor.align === 'end' ? anchor.x - menu.width : anchor.x
  const left = clamp(preferredLeft, margin, viewport.width - menu.width - margin)
  const fitsBelow = anchor.y + menu.height <= viewport.height - margin
  const preferredTop = fitsBelow ? anchor.y : anchor.above - menu.height
  const top = clamp(preferredTop, margin, viewport.height - menu.height - margin)
  return { left, top }
}
