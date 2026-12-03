import { clampZoom, notchStep, type ZoomWheelIntent } from '@neuprose/ui'

export const DOCS_ZOOM_MIN = 10
export const DOCS_ZOOM_MAX = 500

export function clampDocsZoom(zoom: number): number {
  return clampZoom(zoom, DOCS_ZOOM_MIN, DOCS_ZOOM_MAX)
}

export function stepDocsZoom(zoom: number, dir: 1 | -1): number {
  return clampDocsZoom(Math.round(zoom) + dir * 10)
}

export function nextDocsZoom(
  zoom: number,
  intent: Exclude<ZoomWheelIntent, null>,
  deltaY: number,
): number {
  if (intent === 'pinch') return clampDocsZoom(zoom - deltaY * 0.6)
  const dir = intent === 'zoom-in' ? 1 : -1
  return Math.round(notchStep(zoom / 100, dir, DOCS_ZOOM_MIN / 100, DOCS_ZOOM_MAX / 100) * 100)
}

export type ZoomFitMode = 'width' | 'text' | 'page' | 'multi'
