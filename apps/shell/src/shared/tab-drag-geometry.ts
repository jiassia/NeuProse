export const TAB_STRIP_HEIGHT = 40

export function tabStripHeight(scale = 1): number {
  return Math.round(TAB_STRIP_HEIGHT * scale)
}

export const TEAR_OFF_SLACK = 28

export const DOCK_BAND_SLACK = 8

export const DOCK_DWELL_MS = 180

export interface Rect {
  x: number
  y: number
  width: number
  height: number
}

export function isSettledRect(rect: Rect): boolean {
  return (
    Number.isFinite(rect.x) &&
    Number.isFinite(rect.y) &&
    Number.isFinite(rect.width) &&
    Number.isFinite(rect.height) &&
    rect.width > 0 &&
    rect.height > 0
  )
}

export function isBeyondBand(y: number, top: number, bottom: number, slack: number): boolean {
  return y < top - slack || y > bottom + slack
}

export function pointInRect(x: number, y: number, rect: Rect): boolean {
  return x >= rect.x && x < rect.x + rect.width && y >= rect.y && y < rect.y + rect.height
}

export function dockBand(
  shellContentBounds: Rect,
  slack: number = DOCK_BAND_SLACK,
  scale = 1,
): Rect {
  return {
    x: shellContentBounds.x,
    y: shellContentBounds.y - slack,
    width: shellContentBounds.width,
    height: tabStripHeight(scale) + 2 * slack,
  }
}

export interface TabRect {
  left: number
  width: number
}

export function insertionIndexForX(rects: readonly TabRect[], x: number): number {
  for (let i = 1; i < rects.length; i++) {
    if (x < rects[i].left + rects[i].width / 2) return i
  }
  return Math.max(1, rects.length)
}
