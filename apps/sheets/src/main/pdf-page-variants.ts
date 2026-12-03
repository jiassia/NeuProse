export type PageVariant = 'odd' | 'even' | 'first'

export interface VariantFlags {
  readonly hasFirst: boolean
  readonly hasEven: boolean
}

export function variantForPage(pageNumber: number, flags: VariantFlags): PageVariant {
  if (pageNumber === 1 && flags.hasFirst) return 'first'
  if (pageNumber % 2 === 0 && flags.hasEven) return 'even'
  return 'odd'
}

export function evenPageRanges(total: number): string {
  const pages: string[] = []
  for (let page = 2; page <= total; page += 2) pages.push(String(page))
  return pages.join(',')
}

export interface StitchStep {

  readonly page: number
  readonly source: PageVariant

  readonly index: number
}

export function stitchPlan(total: number, flags: VariantFlags): StitchStep[] {
  const steps: StitchStep[] = []
  for (let page = 1; page <= total; page += 1) {
    const source = variantForPage(page, flags)
    steps.push({
      page,
      source,
      index: source === 'first' ? 0 : source === 'even' ? page / 2 - 1 : page - 1,
    })
  }
  return steps
}
