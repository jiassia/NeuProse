export function validPrintDim(v: unknown): v is number {
  return typeof v === 'number' && Number.isFinite(v) && v >= 144 && v <= 72000
}

export function validPrintScale(scale: unknown): boolean {
  return (
    scale === undefined ||
    (typeof scale === 'number' && Number.isFinite(scale) && scale >= 0.1 && scale <= 5)
  )
}

export function validPrintGeometry(
  pageWidthTwips: unknown,
  pageHeightTwips: unknown,
  scale?: unknown,
): boolean {
  return validPrintDim(pageWidthTwips) && validPrintDim(pageHeightTwips) && validPrintScale(scale)
}

export function printScaleOption(scale: unknown): { scale: number } | Record<string, never> {
  return typeof scale === 'number' && Number.isFinite(scale) && scale > 0 && scale !== 1
    ? { scale }
    : {}
}

export function validPrintPaper(
  paper: unknown,
): { widthTwips: number; heightTwips: number } | null {
  if (typeof paper !== 'object' || paper === null) return null
  const p = paper as Record<string, unknown>
  if (!validPrintDim(p.widthTwips) || !validPrintDim(p.heightTwips)) return null
  return { widthTwips: p.widthTwips, heightTwips: p.heightTwips }
}

export function printPaperOption(
  paper: unknown,
): { pageSize: { width: number; height: number } } | Record<string, never> {
  const geometry = validPrintPaper(paper)
  if (!geometry) return {}
  return {
    pageSize: {

      width: Math.round((geometry.widthTwips * 25_400) / 1440),
      height: Math.round((geometry.heightTwips * 25_400) / 1440),
    },
  }
}

export { printJobOptions } from '@neuprose/electron-utils/print-job'
export type { PrintDuplex, PrintJobOptions } from '@neuprose/electron-utils/print-job'
