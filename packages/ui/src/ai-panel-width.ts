export const AI_PANEL_WIDTH_DEFAULT = 360
export const AI_PANEL_WIDTH_MIN = 280

export const AI_PANEL_WIDTH_MAX = 720

export function maxAiPanelWidth(): number {

  return Math.max(
    AI_PANEL_WIDTH_MIN,
    Math.min(AI_PANEL_WIDTH_MAX, Math.round(window.innerWidth * 0.6)),
  )
}

export function clampAiPanelWidth(w: number): number {
  return Math.min(Math.max(w, AI_PANEL_WIDTH_MIN), maxAiPanelWidth())
}

export function loadAiPanelWidth(key: string): number | null {
  const saved = Number(localStorage.getItem(key))
  return Number.isFinite(saved) && saved > 0
    ? Math.min(Math.max(saved, AI_PANEL_WIDTH_MIN), AI_PANEL_WIDTH_MAX)
    : null
}

export function saveAiPanelWidth(key: string, width: number): void {
  localStorage.setItem(key, String(Math.round(width)))
}
