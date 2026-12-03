export type PrintJob = 'pdf' | 'printer'

const MAX_ZOOM = 10
const MIN_ZOOM = 0.5

const isWindows = (platform: string) => /^win/i.test(platform)

export function printZoom(
  dpr: number = window.devicePixelRatio,
  job: PrintJob = 'pdf',
  platform: string = navigator.platform,
): number {
  if (!(dpr > 0) || Math.abs(dpr - 1) < 1e-3) return 1
  if (job === 'printer' && isWindows(platform)) return 1
  const zoom = Math.min(Math.max(dpr, MIN_ZOOM), MAX_ZOOM)
  return job === 'printer' ? 100 / Math.round(100 / zoom) : zoom
}

const previewRoot = () => document.querySelector<HTMLElement>('.pagination-preview')

export function setPrintZoom(job: PrintJob = 'pdf'): number {
  const zoom = printZoom(undefined, job)
  if (zoom !== 1) previewRoot()?.style.setProperty('--pv-print-zoom', String(zoom))
  return 1 / zoom
}

export function clearPrintZoom(): void {
  previewRoot()?.style.removeProperty('--pv-print-zoom')
}
