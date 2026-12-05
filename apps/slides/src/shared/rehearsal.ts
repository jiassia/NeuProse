/** Native part names stay with slides when the deck order changes. */
export interface RehearsalSource {
  documentPath: string | null
  partPaths: string[]
}

export function recordedSlideTargets<T extends { slideIndex: number }>(
  source: RehearsalSource,
  documentPath: string | null,
  current: readonly { path: string }[],
  records: readonly T[],
): T[] | null {
  if (source.documentPath !== documentPath) return null
  const byPart = new Map(current.map((slide, index) => [slide.path, index]))
  const result = []
  for (const record of records) {
    const part = source.partPaths[record.slideIndex]
    const index = part ? byPart.get(part) : undefined
    if (index === undefined) return null
    result.push({ ...record, slideIndex: index })
  }
  return result
}
