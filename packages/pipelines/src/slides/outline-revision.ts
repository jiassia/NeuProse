export interface OutlineRevisionSlide {
  id: string
  title?: string
  role?: string
  pageType?: string
  layoutVariant?: string
  conclusion?: string
  purpose?: string
  visualIntent?: string
  facts?: readonly unknown[]
  claimIds?: readonly string[]
  datasetIds?: readonly string[]
  assetIds?: readonly string[]
  sourceIds?: readonly string[]
  bullets?: readonly string[]
  dependencies?: readonly string[]
}

export interface OutlineDiffResult {
  addedSlideIds: string[]
  removedSlideIds: string[]
  modifiedSlideIds: string[]
  unchangedSlideIds: string[]
  orderChanged: boolean
  affectedSlideIds: string[]
}

export interface OutlineDiffOptions {
  invalidateToc?: boolean
}

const normalizeText = (value?: string): string =>
  value?.normalize('NFC').trim().replace(/\s+/gu, ' ') ?? ''
const normalizeTag = (value?: string): string => normalizeText(value).toLowerCase()
const normalizeIds = (ids?: readonly string[]): string[] => [...new Set(ids)].sort()

function normalizeFact(value: unknown): unknown {
  if (typeof value === 'string') return normalizeText(value)
  if (Array.isArray(value)) return value.map(normalizeFact)
  if (value !== null && typeof value === 'object') {
    return Object.fromEntries(
      Object.entries(value)
        .filter(([, entry]) => entry !== undefined)
        .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
        .map(([key, entry]) => [key, normalizeFact(entry)]),
    )
  }
  return value
}

function semanticSignature(slide: OutlineRevisionSlide): string {
  return JSON.stringify([
    ...[slide.title, slide.conclusion, slide.purpose, slide.visualIntent].map(normalizeText),
    ...[slide.role, slide.pageType, slide.layoutVariant].map(normalizeTag),
    (slide.facts ?? []).map(normalizeFact),
    (slide.bullets ?? []).map(normalizeText),
    ...[slide.claimIds, slide.datasetIds, slide.assetIds, slide.sourceIds, slide.dependencies].map(
      normalizeIds,
    ),
  ])
}

function indexSlides(slides: readonly OutlineRevisionSlide[]): Map<string, number> {
  const index = new Map<string, number>()
  slides.forEach(({ id }, position) => {
    if (!id.trim() || index.has(id)) throw new Error(`大纲页 ID 为空或重复：${id}`)
    index.set(id, position)
  })
  return index
}

export function diffOutlinePlans<P extends OutlineRevisionSlide, N extends OutlineRevisionSlide>(
  prevSlides: readonly P[],
  nextSlides: readonly N[],
  options: OutlineDiffOptions = {},
): OutlineDiffResult {
  const prevIndex = indexSlides(prevSlides)
  const nextIndex = indexSlides(nextSlides)
  const removedSlideIds = prevSlides.filter(({ id }) => !nextIndex.has(id)).map(({ id }) => id)
  const addedSlideIds: string[] = []
  const modifiedSlideIds: string[] = []
  const unchangedSlideIds: string[] = []
  const retained: { id: string; oldIndex: number }[] = []
  const shifted = new Set<string>()
  let headingChanged = false

  nextSlides.forEach((slide, index) => {
    const { id } = slide
    const oldIndex = prevIndex.get(id)
    if (oldIndex === undefined) {
      addedSlideIds.push(id)
      return
    }
    const old = prevSlides[oldIndex]
    retained.push({ id, oldIndex })
    if (oldIndex !== index) shifted.add(id)
    if (
      normalizeText(old.title) !== normalizeText(slide.title) ||
      normalizeText(old.conclusion) !== normalizeText(slide.conclusion)
    )
      headingChanged = true
    const bucket =
      semanticSignature(old) === semanticSignature(slide) ? unchangedSlideIds : modifiedSlideIds
    bucket.push(id)
  })

  const reordered = new Set<string>()
  let max = -1
  for (const { id, oldIndex } of retained) {
    if (oldIndex < max) reordered.add(id)
    max = Math.max(max, oldIndex)
  }
  let min = Infinity
  for (let index = retained.length - 1; index >= 0; index--) {
    const { id, oldIndex } = retained[index]
    if (oldIndex > min) reordered.add(id)
    min = Math.min(min, oldIndex)
  }
  const orderChanged = reordered.size > 0

  const dependents = new Map<string, Set<string>>()
  for (const slide of [...prevSlides, ...nextSlides]) {
    if (!prevIndex.has(slide.id) || !nextIndex.has(slide.id)) continue
    for (const dependency of slide.dependencies ?? []) {
      let ids = dependents.get(dependency)
      if (!ids) dependents.set(dependency, (ids = new Set()))
      ids.add(slide.id)
    }
  }
  const invalidated = new Set([...addedSlideIds, ...modifiedSlideIds, ...shifted])
  const dependencySeeds = new Set([
    ...addedSlideIds,
    ...removedSlideIds,
    ...modifiedSlideIds,
    ...reordered,
  ])
  for (const id of dependencySeeds) {
    for (const dependent of dependents.get(id) ?? []) {
      invalidated.add(dependent)
      dependencySeeds.add(dependent)
    }
  }
  const invalidateToc =
    options.invalidateToc !== false &&
    (addedSlideIds.length > 0 || removedSlideIds.length > 0 || orderChanged || headingChanged)
  const affectedSlideIds = nextSlides
    .filter(
      ({ id, role, pageType }) =>
        invalidated.has(id) ||
        (invalidateToc && [role, pageType].some((tag) => normalizeTag(tag) === 'toc')),
    )
    .map(({ id }) => id)
  return {
    addedSlideIds,
    removedSlideIds,
    modifiedSlideIds,
    unchangedSlideIds,
    orderChanged,
    affectedSlideIds,
  }
}

export interface RepresentativeSampleSlide {
  slideId: string
  index: number
  reason: string
}

const sampleReasons = [
  '数据或指标分析页',
  '技术路线或方法论页',
  '核心方案或内容页',
  '普通正文页',
  '目录、章节或结束页',
  '整稿仅有封面页',
]

function samplePriority(slide: OutlineRevisionSlide): number {
  const tags = [slide.role, slide.pageType].map(normalizeTag)
  const layout = normalizeTag(slide.layoutVariant)
  const layoutTags = layout.split(/[^a-z0-9]+/)
  const has = (pattern: RegExp): boolean =>
    [...tags, ...layoutTags].some((tag) => pattern.test(tag))
  if (tags.includes('cover') || layoutTags[0] === 'cover') return 5
  if (
    slide.datasetIds?.length ||
    has(/^(data|metric|metrics|chart|analysis|kpi|plot|scatter|histogram|heatmap)$/)
  )
    return 0
  if (has(/^(architecture|comparison|workflow|methodology|framework)$/)) return 1
  if (
    tags.some((tag) => /^(toc|section|closing)$/.test(tag)) ||
    /^(toc|section|closing)$/.test(layoutTags[0])
  )
    return 4
  if (has(/^(product|solution|content|feature)$/)) return 2
  return 3
}

export function selectRepresentativeSampleSlide<T extends OutlineRevisionSlide>(
  slides: readonly T[],
): RepresentativeSampleSlide {
  if (slides.length === 0) throw new Error('无法从空大纲选择代表性样页')
  let bestIndex = 0
  let bestPriority = Infinity
  let bestScore = -1
  slides.forEach((slide, index) => {
    const priority = samplePriority(slide)
    const score =
      normalizeIds(slide.datasetIds).length +
      normalizeIds(slide.claimIds).length +
      (slide.facts?.length ?? 0) +
      (slide.bullets?.filter((bullet) => normalizeText(bullet)).length ?? 0)
    if (priority < bestPriority || (priority === bestPriority && score > bestScore)) {
      bestIndex = index
      bestPriority = priority
      bestScore = score
    }
  })
  return { slideId: slides[bestIndex].id, index: bestIndex, reason: sampleReasons[bestPriority] }
}
