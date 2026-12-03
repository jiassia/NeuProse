import { readAppSettings, writeAppSetting } from './app-settings'

export const WINDOW_BOUNDS_KEY = 'windowBounds'

export const SHELL_WINDOW_DEFAULT_WIDTH = 1360
export const SHELL_WINDOW_DEFAULT_HEIGHT = 900
export const SHELL_WINDOW_MIN_WIDTH = 720
export const SHELL_WINDOW_MIN_HEIGHT = 550

const MAX_DIMENSION = 8192

const MIN_VISIBLE_WIDTH = 120

const MIN_VISIBLE_STRIP_HEIGHT = 12
const TITLE_STRIP_HEIGHT = 40

export const WINDOW_BOUNDS_SAVE_DEBOUNCE_MS = 500

export interface WindowRect {
  x: number
  y: number
  width: number
  height: number
}

export interface ShellWindowState extends WindowRect {

  maximized: boolean
}

function isFiniteNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value)
}

export function parseShellWindowState(value: unknown): ShellWindowState | null {
  if (typeof value !== 'object' || value === null) return null
  const record = value as Record<string, unknown>
  if (
    !isFiniteNumber(record.x) ||
    !isFiniteNumber(record.y) ||
    !isFiniteNumber(record.width) ||
    !isFiniteNumber(record.height)
  ) {
    return null
  }
  const state: ShellWindowState = {
    x: Math.round(record.x),
    y: Math.round(record.y),
    width: Math.round(record.width),
    height: Math.round(record.height),
    maximized: record.maximized === true,
  }
  if (state.width < SHELL_WINDOW_MIN_WIDTH || state.height < SHELL_WINDOW_MIN_HEIGHT) return null
  if (state.width > MAX_DIMENSION || state.height > MAX_DIMENSION) return null
  return state
}

export function isShellWindowVisible(state: WindowRect, workAreas: readonly WindowRect[]): boolean {
  const strip = Math.min(state.height, TITLE_STRIP_HEIGHT)
  return workAreas.some((area) => {
    const overlapWidth =
      Math.min(state.x + state.width, area.x + area.width) - Math.max(state.x, area.x)
    const overlapHeight =
      Math.min(state.y + strip, area.y + area.height) - Math.max(state.y, area.y)
    return (
      overlapWidth >= MIN_VISIBLE_WIDTH &&
      overlapHeight >= Math.min(strip, MIN_VISIBLE_STRIP_HEIGHT)
    )
  })
}

export function readShellWindowState(
  settingsPath: string,
  workAreas: readonly WindowRect[],
): ShellWindowState | null {
  const parsed = parseShellWindowState(readAppSettings(settingsPath)[WINDOW_BOUNDS_KEY])
  if (!parsed) return null
  return isShellWindowVisible(parsed, workAreas) ? parsed : null
}

export interface ShellWindowSource {
  isMaximized(): boolean
  isMinimized?(): boolean
  getNormalBounds(): WindowRect
}

export function persistShellWindowState(settingsPath: string, win: ShellWindowSource): void {
  const { x, y, width, height } = win.getNormalBounds()

  const maximized = win.isMinimized?.()
    ? (parseShellWindowState(readAppSettings(settingsPath)[WINDOW_BOUNDS_KEY])?.maximized ?? false)
    : win.isMaximized()
  writeAppSetting(settingsPath, WINDOW_BOUNDS_KEY, {
    x: Math.round(x),
    y: Math.round(y),
    width: Math.round(width),
    height: Math.round(height),
    maximized,
  })
}

export function installShellWindowBoundsPersistence(
  settingsPath: string,
  win: ShellWindowSource & {
    on(event: string, listener: () => void): unknown
    isDestroyed(): boolean
  },
): void {
  let saveTimer: ReturnType<typeof setTimeout> | null = null
  const save = (): void => {
    if (saveTimer) {
      clearTimeout(saveTimer)
      saveTimer = null
    }
    if (win.isDestroyed()) return
    try {
      persistShellWindowState(settingsPath, win)
    } catch (err) {

      console.warn('[shell] window bounds were not saved:', err)
    }
  }
  const schedule = (): void => {
    if (saveTimer) clearTimeout(saveTimer)
    saveTimer = setTimeout(save, WINDOW_BOUNDS_SAVE_DEBOUNCE_MS)
  }
  win.on('move', schedule)
  win.on('resize', schedule)
  win.on('close', save)
}
