export type SheetsCanvasTheme = 'light' | 'dark'

export interface SheetsCanvasPalette {
  readonly shapeGhostFill: string
  readonly shapeGhostBorder: string
  readonly traceArrow: string
  readonly selectionFrame: string
  readonly selectionHandleFill: string
}

export const SHEETS_CANVAS_COLORS: Record<SheetsCanvasTheme, SheetsCanvasPalette> = {
  light: {
    shapeGhostFill: 'rgba(0, 102, 214, 0.14)',
    shapeGhostBorder: '#0066d6',
    traceArrow: '#1f5aa8',
    selectionFrame: '#217346',
    selectionHandleFill: '#ffffff',
  },
  dark: {
    shapeGhostFill: 'rgba(64, 156, 255, 0.20)',
    shapeGhostBorder: '#409cff',
    traceArrow: '#60a5fa',
    selectionFrame: '#34a853',
    selectionHandleFill: '#ffffff',
  },
} as const

export function resolveSheetsCanvasTheme(): SheetsCanvasTheme {
  if (typeof document !== 'undefined') {
    const attr = document.documentElement.getAttribute('data-theme')
    if (attr === 'dark' || attr === 'light') return attr
    if (document.documentElement.classList.contains('univer-dark')) return 'dark'
  }
  if (typeof window !== 'undefined' && typeof window.matchMedia === 'function') {
    if (window.matchMedia('(prefers-color-scheme: dark)').matches) return 'dark'
  }
  return 'light'
}

export function getSheetsCanvasColors(
  theme: SheetsCanvasTheme = resolveSheetsCanvasTheme(),
): SheetsCanvasPalette {
  return SHEETS_CANVAS_COLORS[theme]
}
