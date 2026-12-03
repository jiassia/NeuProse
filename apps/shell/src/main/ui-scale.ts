import { webContents } from 'electron'

import { readAppSettings, writeAppSetting } from './app-settings'

export const UI_SCALE_KEY = 'uiScale'

export const UI_SCALE_STEPS = [1, 1.1, 1.25, 1.5] as const

export const UI_SCALE_MIN = UI_SCALE_STEPS[0]
export const UI_SCALE_MAX = UI_SCALE_STEPS[UI_SCALE_STEPS.length - 1]

export function readUiScale(settingsPath: string): number {
  const stored: unknown = readAppSettings(settingsPath)[UI_SCALE_KEY]
  return typeof stored === 'number' && Number.isFinite(stored) ? clampUiScale(stored) : UI_SCALE_MIN
}

export function clampUiScale(scale: number): number {
  return Math.min(UI_SCALE_MAX, Math.max(UI_SCALE_MIN, scale))
}

export function stepUiScale(scale: number, direction: 1 | -1): number {
  const next =
    direction === 1
      ? UI_SCALE_STEPS.find((step) => step > scale + 1e-9)
      : UI_SCALE_STEPS.filter((step) => step < scale - 1e-9).at(-1)
  return next ?? clampUiScale(scale)
}

export function applyUiScaleTo(contents: Electron.WebContents, scale: number): void {
  if (contents.isDestroyed()) return
  void contents
    .executeJavaScript(
      `document.documentElement.style.setProperty('--ui-scale', '${clampUiScale(scale)}')`,
    )
    .catch(() => {

    })
}

export function applyUiScaleToAll(scale: number): void {
  for (const contents of webContents.getAllWebContents()) {
    if (contents.isDestroyed()) continue
    applyUiScaleTo(contents, scale)
  }
}

export function setUiScale(settingsPath: string, scale: number): number {
  const next = clampUiScale(scale)
  writeAppSetting(settingsPath, UI_SCALE_KEY, next)
  applyUiScaleToAll(next)
  for (const listener of changeListeners) listener(next)
  return next
}

const changeListeners = new Set<(scale: number) => void>()

export function onUiScaleChanged(listener: (scale: number) => void): void {
  changeListeners.add(listener)
}

export function changeUiScale(settingsPath: string, direction: 1 | -1 | 0): number {
  if (direction === 0) return setUiScale(settingsPath, UI_SCALE_MIN)
  return setUiScale(settingsPath, stepUiScale(readUiScale(settingsPath), direction))
}
