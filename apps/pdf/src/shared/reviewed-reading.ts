import type { PdfReviewedRegion } from './ipc'

/** Keep the original page reading and identify each separate, author-confirmed area. */
export function includeReviewedRegions(text: string, regions: readonly PdfReviewedRegion[]) {
  if (!regions.length) return text
  return [text, ...regions.filter(region => region.text && !region.feedback?.unreadable).map(region =>
    '[p. ' + region.page + ' · ' + region.rect.join(', ') + '] ' + region.text)].filter(Boolean).join('\n\n')
}
