import type { TitleBarOverlay } from 'electron'

import { tabStripHeight } from '../shared/tab-drag-geometry'

export function tabStripOverlay(dark: boolean, uiScale = 1): TitleBarOverlay {
  const height = tabStripHeight(uiScale)
  return dark
    ? { color: '#17171a', symbolColor: '#f5f5f7', height }
    : { color: '#f5f5f7', symbolColor: '#1d1d1f', height }
}
