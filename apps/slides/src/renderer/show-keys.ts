export type ShowScreen = 'none' | 'black' | 'white'

export interface ShowKeyState {
  screen: ShowScreen

  digits: string
}

export const INITIAL_SHOW_KEYS: ShowKeyState = { screen: 'none', digits: '' }

export type ShowKeyAction =
  | { type: 'exit' }
  | { type: 'next' }
  | { type: 'prev' }
  | { type: 'first' }
  | { type: 'last' }

  | { type: 'goto'; slideNumber: number }

  | { type: 'none' }

const NONE: ShowKeyAction = { type: 'none' }

const NAV_KEYS: Record<string, 'next' | 'prev' | 'first' | 'last'> = {
  ArrowRight: 'next',
  ArrowDown: 'next',
  ' ': 'next',
  Enter: 'next',
  PageDown: 'next',
  ArrowLeft: 'prev',
  ArrowUp: 'prev',
  PageUp: 'prev',
  Home: 'first',
  End: 'last',
}

const SCREEN_KEYS: Record<string, ShowScreen> = {
  b: 'black',
  B: 'black',
  '.': 'black',
  w: 'white',
  W: 'white',
  ',': 'white',
}

export function reduceShowKey(
  state: ShowKeyState,
  key: string,
): { state: ShowKeyState; action: ShowKeyAction } | null {
  if (key === 'Escape') {
    if (state.digits) return { state: { ...state, digits: '' }, action: NONE }
    return { state, action: { type: 'exit' } }
  }

  if (state.screen !== 'none') return { state: { screen: 'none', digits: '' }, action: NONE }
  if (/^[0-9]$/.test(key)) {
    return { state: { ...state, digits: (state.digits + key).slice(-4) }, action: NONE }
  }
  const screen = SCREEN_KEYS[key]
  if (screen) return { state: { screen, digits: '' }, action: NONE }
  if (key === 'Enter' && state.digits) {
    return {
      state: { ...state, digits: '' },
      action: { type: 'goto', slideNumber: parseInt(state.digits, 10) },
    }
  }
  const nav = NAV_KEYS[key]
  if (!nav) return null
  return { state: { ...state, digits: '' }, action: { type: nav } }
}

export function toggleScreen(
  state: ShowKeyState,
  screen: Exclude<ShowScreen, 'none'>,
): ShowKeyState {
  return { screen: state.screen === screen ? 'none' : screen, digits: '' }
}

export function gotoPosition(slideNumber: number, order: readonly number[]): number | null {
  if (!Number.isFinite(slideNumber) || slideNumber < 1 || order.length === 0) return null
  const target = slideNumber - 1
  let best = -1
  for (let p = 0; p < order.length; p++) {
    const idx = order[p]!
    if (idx >= target && (best < 0 || idx < order[best]!)) best = p
  }
  return best >= 0 ? best : order.length - 1
}

export function reduceAudienceNav(
  state: ShowKeyState,
  action: 'next' | 'prev' | 'exit',
): { state: ShowKeyState; action: ShowKeyAction } {
  if (action === 'exit') return { state, action: { type: 'exit' } }
  if (state.screen !== 'none') return { state: INITIAL_SHOW_KEYS, action: NONE }
  return { state: { ...state, digits: '' }, action: { type: action } }
}

export function pushVisited(stack: readonly number[], pos: number): number[] {
  if (stack[stack.length - 1] === pos) return [...stack]
  return [...stack.slice(-99), pos]
}
