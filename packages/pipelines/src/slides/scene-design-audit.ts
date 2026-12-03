import { sameRequiredText, type Scene, type TrustedLedger } from './scene-contract'

export interface SceneDesignFinding {
  readonly slideId: string
  readonly code: 'missing-title' | 'sparse-slide' | 'duplicate-text' | 'body-too-small'
  readonly message: string
  readonly elementId?: string
}

export interface SceneDesignAuditOptions {

  readonly minContentCoverage?: number

  readonly minBodyFontPt?: number

  readonly minDuplicateChars?: number

  readonly trustedLedger?: Pick<TrustedLedger, 'requirements'>
}

const GRID_X = 64
const GRID_Y = 36

function textOf(element: Scene['slides'][number]['elements'][number]): string {
  return element.type === 'text' ? element.runs.map((run) => run.text).join('') : ''
}

function normalize(text: string): string {
  return text.replace(/[\s\p{P}]+/gu, '').toLowerCase()
}

export function auditSceneDesign(
  scene: Scene,
  opts: SceneDesignAuditOptions = {},
): SceneDesignFinding[] {
  const minCoverage = opts.minContentCoverage ?? 0.14
  const minBodyFontPt = opts.minBodyFontPt ?? 14
  const minDuplicateChars = opts.minDuplicateChars ?? 12
  const { width, height } = scene.canvas
  const findings: SceneDesignFinding[] = []
  const requiredText = new Map(
    (opts.trustedLedger?.requirements ?? [])
      .filter((requirement) => requirement.kind === 'exact-text')
      .map((requirement) => [JSON.stringify([requirement.slideId, requirement.elementId]), requirement]),
  )
  type Occurrence = { slideId: string; elementId: string; required: boolean }
  const seenText = new Map<string, Occurrence[]>()
  const duplicateFindings = new Map<string, SceneDesignFinding>()
  const markDuplicate = (duplicate: Occurrence, original: Occurrence) => {
    const id = JSON.stringify([duplicate.slideId, duplicate.elementId])
    if (!duplicateFindings.has(id))
      duplicateFindings.set(id, {
        slideId: duplicate.slideId,
        elementId: duplicate.elementId,
        code: 'duplicate-text',
        message: `Text ${duplicate.elementId} on ${duplicate.slideId} repeats ${original.elementId} on ${original.slideId}: write page-specific content (for a summary page, synthesize conclusions and next actions instead of copying earlier sentences).`,
      })
  }

  scene.slides.forEach((slide, index) => {
    const content = slide.elements.filter((element) => element.role !== 'decoration')
    const hasTitle = content.some(
      (element) => element.role === 'title' && element.type === 'text' && textOf(element).trim(),
    )
    if (!hasTitle)
      findings.push({
        slideId: slide.id,
        code: 'missing-title',
        message: `Slide ${slide.id} has no visible title: add a text element with role="title" that states the page's conclusion (large, top of the page).`,
      })

    if (index > 0) {

      let covered = 0
      for (let gy = 0; gy < GRID_Y; gy++) {
        const y = ((gy + 0.5) / GRID_Y) * height
        for (let gx = 0; gx < GRID_X; gx++) {
          const x = ((gx + 0.5) / GRID_X) * width
          if (content.some((e) => x >= e.box.x && x <= e.box.x + e.box.width && y >= e.box.y && y <= e.box.y + e.box.height))
            covered++
        }
      }
      const coverage = covered / (GRID_X * GRID_Y)
      if (coverage < minCoverage)
        findings.push({
          slideId: slide.id,
          code: 'sparse-slide',
          message: `Slide ${slide.id} is mostly empty (content covers ${(coverage * 100).toFixed(0)}% < ${(minCoverage * 100).toFixed(0)}% of the canvas): use a layout that fills the content area (cards, columns, a key-number block, a native table or diagram) instead of a few short lines.`,
        })
    }

    for (const element of content) {
      if (element.type !== 'text') continue
      if ((element.role === 'body' || element.role === 'evidence') && element.fontSizePt < minBodyFontPt)
        findings.push({
          slideId: slide.id,
          elementId: element.id,
          code: 'body-too-small',
          message: `Body text ${element.id} on ${slide.id} is ${element.fontSizePt}pt (< ${minBodyFontPt}pt): enlarge it or reduce the copy.`,
        })
      if (element.role === 'title' || element.role === 'label' || element.role === 'source') continue
      const text = textOf(element)
      const key = normalize(text)
      if (key.length < minDuplicateChars) continue
      const requirement = requiredText.get(JSON.stringify([slide.id, element.id]))
      const occurrence: Occurrence = {
        slideId: slide.id,
        elementId: element.id,
        required: requirement?.kind === 'exact-text' && sameRequiredText(text, requirement.expectedText),
      }
      const previous = seenText.get(key) ?? []
      const otherSlides = previous.filter((other) => other.slideId !== slide.id)
      if (occurrence.required) {

        for (const other of otherSlides.filter((candidate) => !candidate.required))
          markDuplicate(other, occurrence)
      } else if (otherSlides.length) {
        markDuplicate(occurrence, otherSlides[0]!)
      }
      previous.push(occurrence)
      seenText.set(key, previous)
    }
  })
  findings.push(...duplicateFindings.values())
  return findings
}
