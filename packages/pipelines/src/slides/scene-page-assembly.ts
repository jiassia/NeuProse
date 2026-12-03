import { contrastRatio } from './presentation-design'
import {
  describeRequiredElements,
  sameRequiredText,
  SceneValidationError,
  type RequiredElementSummary,
  type Scene,
  type SceneAsset,
  type SceneBox,
  type SceneClaim,
  type SceneDataset,
  type SceneElement,
  type SceneRequirement,
  type SceneSlide,
  type SceneSource,
} from './scene-contract'

type StandaloneRequirement = SceneRequirement | RequiredElementSummary
export interface StandaloneSceneSlideContext {
  canvas: Pick<Scene['canvas'], 'width' | 'height'> & Partial<Pick<Scene['canvas'], 'unit'>>
  tokens?: Partial<Scene['tokens']>
  requirements?: readonly StandaloneRequirement[]
  requiredElements?: readonly StandaloneRequirement[]
  minContrastRatio?: number
  duplicateTextMinLength?: number
}

export interface StandaloneSlideValidationIssue {
  code:
    | 'REQUIRED_ELEMENT_MISSING'
    | 'REQUIRED_ELEMENT_TYPE_MISMATCH'
    | 'REQUIRED_ELEMENT_HIDDEN'
    | 'REQUIRED_ELEMENT_EMPTY'
    | 'REQUIRED_TEXT_MISMATCH'
    | 'OUT_OF_CANVAS'
    | 'EMPTY_TABLE'
    | 'DUPLICATE_TEXT'
    | 'LOW_CONTRAST'
  elementId: string
  message: string
  requirementId?: string
  relatedElementId?: string
}

export interface StandaloneSlideValidationResult {
  valid: boolean
  slideId: string
  issues: StandaloneSlideValidationIssue[]
}

const boxTolerance = 0.01
const joinedText = (el: Extract<SceneElement, { type: 'text' }>): string =>
  el.runs.map(({ text }) => text).join('')
const hasCellText = (rows: readonly (readonly string[])[]): boolean =>
  rows.some((row) => row.some((cell) => /\S/u.test(cell)))

function contains(outer: SceneBox, inner: SceneBox): boolean {
  return (
    inner.x >= outer.x &&
    inner.y >= outer.y &&
    inner.x + inner.width <= outer.x + outer.width + boxTolerance &&
    inner.y + inner.height <= outer.y + outer.height + boxTolerance
  )
}

function hasContent(el: SceneElement): boolean {
  switch (el.type) {
    case 'text':
      return /\S/u.test(joinedText(el))
    case 'table':
      return hasCellText(el.rows.slice(el.headerRows))
    case 'chart':
      return Boolean(el.dataRef.trim())
    case 'image':
      return Boolean(el.assetRef.trim())
    case 'connector':
      return Boolean(el.fromId.trim() && el.toId.trim())
    case 'shape':
      return Boolean(el.fill.trim())
    case 'equation':
      return Boolean(el.latex.trim())
  }
}

export function validateStandaloneSceneSlide(
  slide: SceneSlide,
  context: StandaloneSceneSlideContext,
): StandaloneSlideValidationResult {
  const issues: StandaloneSlideValidationIssue[] = []
  const elements = new Map(slide.elements.map((el) => [el.id, el]))
  const summaries = new Map<string, RequiredElementSummary>()
  for (const item of [...(context.requiredElements ?? []), ...(context.requirements ?? [])]) {
    if (item.slideId !== slide.id) continue
    const summary =
      'elementType' in item ? item : describeRequiredElements({ requirements: [item] })[0]
    summaries.set(summary.requirementId, summary)
  }
  for (const req of summaries.values()) {
    const el = elements.get(req.elementId)
    const add = (code: StandaloneSlideValidationIssue['code'], message: string) =>
      issues.push({ code, elementId: req.elementId, requirementId: req.requirementId, message })
    if (!el) add('REQUIRED_ELEMENT_MISSING', '缺少必填元素')
    else if (el.type !== req.elementType)
      add(
        'REQUIRED_ELEMENT_TYPE_MISMATCH',
        `必填元素类型应为 ${req.elementType}，实际为 ${el.type}`,
      )
    else if (el.role === 'decoration') add('REQUIRED_ELEMENT_HIDDEN', '必填元素不能是装饰元素')
    else if (!hasContent(el)) add('REQUIRED_ELEMENT_EMPTY', '必填元素的内容为空')
    else if (
      el.type === 'text' &&
      req.expectedText !== undefined &&
      !sameRequiredText(joinedText(el), req.expectedText)
    ) {
      add('REQUIRED_TEXT_MISMATCH', '必填元素的文本与预期不一致')
    }
  }

  const canvas: SceneBox = { x: 0, y: 0, ...context.canvas }
  const pageBackground = context.tokens?.background ?? '#FFFFFF'
  const foreground = context.tokens?.foreground ?? '#000000'
  const minContrast = context.minContrastRatio ?? 3
  const minDuplicateLength = context.duplicateTextMinLength ?? 12
  const seenText = new Map<string, string>()


  const ordered = [...slide.elements].sort((a, b) => a.z - b.z)
  const shapes: Extract<SceneElement, { type: 'shape' }>[] = []
  const backgroundFor = (el: SceneElement, containerId?: string): string => {
    const container = containerId ? elements.get(containerId) : undefined
    if (container?.type === 'shape' && container.fill.trim()) return container.fill
    for (let i = shapes.length - 1; i >= 0; i--) {
      if (shapes[i].fill.trim() && contains(shapes[i].box, el.box)) return shapes[i].fill
    }
    return pageBackground
  }
  const checkContrast = (elementId: string, color: string, fill: string, part: string) => {
    const ratio = contrastRatio(color, fill)
    if (ratio < minContrast)
      issues.push({
        code: 'LOW_CONTRAST',
        elementId,
        message: `${part}对比度 ${ratio.toFixed(2)} 低于阈值 ${minContrast}`,
      })
  }
  for (const el of ordered) {
    if (el.type === 'shape') shapes.push(el)
    if (el.type === 'table' && !hasCellText(el.rows.slice(el.headerRows))) {
      issues.push({ code: 'EMPTY_TABLE', elementId: el.id, message: '表格没有非空的数据单元格' })
    }
    if (el.role === 'decoration') continue
    const box = el.box
    if (!(box.width > 0 && box.height > 0 && contains(canvas, box))) {
      issues.push({
        code: 'OUT_OF_CANVAS',
        elementId: el.id,
        message: '可见元素尺寸无效或超出画布',
      })
    }
    if (el.type === 'text') {
      const normalized = joinedText(el)
        .normalize('NFC')
        .replace(/[\s\p{P}]/gu, '')
      if (normalized && Array.from(normalized).length >= minDuplicateLength) {
        const first = seenText.get(normalized)
        if (first !== undefined)
          issues.push({
            code: 'DUPLICATE_TEXT',
            elementId: el.id,
            relatedElementId: first,
            message: '与同页另一文本元素重复',
          })
        else seenText.set(normalized, el.id)
      }
      const background = backgroundFor(el, el.containerId)
      const visibleColors = new Set(
        el.runs.filter(({ text }) => /\S/u.test(text)).map((run) => run.color ?? el.color),
      )
      for (const color of visibleColors) checkContrast(el.id, color, background, '文本')
    } else if (el.type === 'table') {
      const fill = el.fill ?? backgroundFor(el)
      const color = el.color ?? foreground
      if (hasCellText(el.rows.slice(el.headerRows))) checkContrast(el.id, color, fill, '表体')
      if (hasCellText(el.rows.slice(0, el.headerRows))) {
        checkContrast(el.id, el.headerColor ?? color, el.headerFill ?? fill, '表头')
      }
    }
  }
  return { valid: issues.length === 0, slideId: slide.id, issues }
}

export interface AssembleSceneFromPageSlidesParams {
  id?: string
  title?: string
  mode?: Scene['mode']
  canvas: Scene['canvas']
  tokens: Omit<Scene['tokens'], 'fallbackFonts'> & { fallbackFonts: readonly string[] }
  ledgerRef: Scene['ledgerRef']
  sources: readonly SceneSource[]
  claims: readonly SceneClaim[]
  datasets: readonly SceneDataset[]
  assets: readonly SceneAsset[]
  fontFallbacks?: readonly string[]
  orderedSlideIds: readonly string[]
  pageSlides: readonly SceneSlide[]
  strict?: boolean
}

export interface AssembleSceneFromPageSlidesResult {
  scene: Scene
  valid: boolean
  missingSlideIds: string[]
  duplicateSlideIds: string[]
  unexpectedSlideIds: string[]
  errors: SceneValidationError[]
}


export function assembleSceneFromPageSlides(
  params: AssembleSceneFromPageSlidesParams,
): AssembleSceneFromPageSlidesResult {
  const ordered = new Set<string>()
  const duplicates = new Set<string>()
  const unexpected = new Set<string>()
  const pages = new Map<string, SceneSlide>()
  for (const id of params.orderedSlideIds) {
    if (ordered.has(id)) duplicates.add(id)
    ordered.add(id)
  }
  for (const page of params.pageSlides) {
    if (pages.has(page.id)) duplicates.add(page.id)
    else pages.set(page.id, page)
    if (!ordered.has(page.id)) unexpected.add(page.id)
  }
  const missingSlideIds: string[] = []
  const slides: SceneSlide[] = []
  for (const id of ordered) {
    const page = pages.get(id)
    if (page) slides.push(page)
    else missingSlideIds.push(id)
  }
  const duplicateSlideIds = [...duplicates]
  const unexpectedSlideIds = [...unexpected]
  const errors: SceneValidationError[] = []
  const report = (ids: string[], code: string, label: string) => {
    if (ids.length)
      errors.push(new SceneValidationError(code, '$.slides', `${label}：${JSON.stringify(ids)}`))
  }
  report(missingSlideIds, 'MISSING_SLIDE_IDS', '缺少计划页')
  report(duplicateSlideIds, 'DUPLICATE_SLIDE_IDS', '页面 ID 重复')
  report(unexpectedSlideIds, 'UNEXPECTED_SLIDE_IDS', '存在计划外页面')
  if (params.strict && errors.length) {
    throw new SceneValidationError(
      'SCENE_PAGE_ASSEMBLY',
      '$.slides',
      errors.map((error) => error.message).join('；'),
    )
  }
  const deckId = params.id ?? params.ledgerRef.id
  const scene: Scene = {
    schemaVersion: '2.0',
    deckId,
    title: params.title ?? deckId,
    mode: params.mode ?? 'native',
    canvas: { ...params.canvas },
    ledgerRef: { ...params.ledgerRef },
    tokens: {
      ...params.tokens,
      fallbackFonts: [
        ...new Set([...params.tokens.fallbackFonts, ...(params.fontFallbacks ?? [])]),
      ],
    },
    sources: [...params.sources],
    claims: [...params.claims],
    datasets: [...params.datasets],
    assets: [...params.assets],
    slides,
  }
  return {
    scene,
    valid: errors.length === 0,
    missingSlideIds,
    duplicateSlideIds,
    unexpectedSlideIds,
    errors,
  }
}
