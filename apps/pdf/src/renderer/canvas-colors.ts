import { useEffect, useState } from 'react'

export interface PdfCanvasChromeColors {
  readonly selectionStroke: string
  readonly handleFill: string
  readonly handleStroke: string
  readonly cropShade: string
  readonly notePinGlyph: string
  readonly defaultTextInk: string
}

export const PDF_CANVAS_COLORS: Record<'light' | 'dark', PdfCanvasChromeColors> = {
  light: {
    selectionStroke: '#0066d6',
    handleFill: '#ffffff',
    handleStroke: '#0066d6',
    cropShade: 'rgba(24, 30, 46, 0.45)',
    notePinGlyph: '#ffffff',
    defaultTextInk: '#000000',
  },
  dark: {
    selectionStroke: '#63acff',
    handleFill: '#232326',
    handleStroke: '#63acff',
    cropShade: 'rgba(0, 0, 0, 0.56)',
    notePinGlyph: '#ffffff',
    defaultTextInk: '#000000',
  },
}

export function isPdfUiDark(): boolean {
  if (typeof document === 'undefined') return false
  const attr = document.documentElement.getAttribute('data-theme')
  if (attr === 'dark') return true
  if (attr === 'light') return false
  return typeof window !== 'undefined'
    ? (window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false)
    : false
}

export function getPdfCanvasColors(): PdfCanvasChromeColors {
  return isPdfUiDark() ? PDF_CANVAS_COLORS.dark : PDF_CANVAS_COLORS.light
}

export function usePdfCanvasColors(): PdfCanvasChromeColors {
  const [dark, setDark] = useState<boolean>(isPdfUiDark)

  useEffect(() => {
    const sync = (): void => setDark(isPdfUiDark())
    const observer =
      typeof MutationObserver !== 'undefined'
        ? new MutationObserver(sync)
        : null
    observer?.observe(document.documentElement, {
      attributes: true,
      attributeFilter: ['data-theme'],
    })
    const mq = window.matchMedia?.('(prefers-color-scheme: dark)')
    mq?.addEventListener?.('change', sync)
    return () => {
      observer?.disconnect()
      mq?.removeEventListener?.('change', sync)
    }
  }, [])

  return dark ? PDF_CANVAS_COLORS.dark : PDF_CANVAS_COLORS.light
}
