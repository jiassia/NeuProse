import type { Op } from '@neuprose/pptx-ops'

export type PptxSourceFormat = 'markdown' | 'json'

export interface OutlineParagraph {
  text: string

  bullet?: 'char' | 'number'

  level?: number

  bold?: boolean
}

export interface OutlineSlide {
  title?: string
  paragraphs: OutlineParagraph[]
}

const TITLE = { x: 914_400, y: 685_800, cx: 10_363_200, cy: 1_127_760 }
const BODY = { x: 914_400, y: 2_057_400, cx: 10_363_200, cy: 4_114_800 }

const BULLET_STEP = 342_900

export const MAX_OUTLINE_SLIDES = 100

export function parsePptxOutline(format: PptxSourceFormat, content: string): OutlineSlide[] {
  return format === 'json' ? parseJsonOutline(content) : parseMarkdownOutline(content)
}

function parseJsonOutline(raw: string): OutlineSlide[] {
  let parsed: unknown
  try {
    parsed = JSON.parse(raw)
  } catch (error) {
    throw new Error(
      `outline must be valid JSON when format is "json": ${error instanceof Error ? error.message : String(error)}`,
      { cause: error },
    )
  }
  const list = Array.isArray(parsed) ? parsed : (parsed as { slides?: unknown } | null)?.slides
  if (!Array.isArray(list)) {
    throw new Error('outline JSON must be an array of slides or { slides: [...] }')
  }
  return list.map((entry, index) => {
    if (typeof entry === 'string') return { paragraphs: [{ text: entry }] }
    if (typeof entry !== 'object' || entry === null) {
      throw new Error(`slide ${index} must be an object or a string`)
    }
    const obj = entry as { title?: unknown; bullets?: unknown; paragraphs?: unknown }

    const isBullets = Array.isArray(obj.bullets)
    const rawBullets = isBullets ? obj.bullets : Array.isArray(obj.paragraphs) ? obj.paragraphs : []
    return {
      ...(typeof obj.title === 'string' && obj.title.trim() ? { title: obj.title.trim() } : {}),
      paragraphs: (rawBullets as unknown[]).map((b) => {
        if (typeof b === 'string')
          return isBullets ? { text: b, bullet: 'char' as const } : { text: b }
        const bl = b as { text?: unknown; level?: unknown; bullet?: unknown; bold?: unknown }
        if (typeof bl?.text !== 'string')
          throw new Error(`slide ${index}: each bullet needs a "text" string`)
        return {
          text: bl.text,
          ...(bl.bullet === 'number'
            ? { bullet: 'number' as const }
            : bl.bullet === 'char'
              ? { bullet: 'char' as const }
              : isBullets
                ? { bullet: 'char' as const }
                : {}),
          ...(typeof bl.level === 'number' && Number.isInteger(bl.level) && bl.level > 0
            ? { level: bl.level }
            : {}),
          ...(bl.bold === true ? { bold: true } : {}),
        }
      }),
    }
  })
}

function parseMarkdownOutline(raw: string): OutlineSlide[] {
  const slides: OutlineSlide[] = []
  let current: OutlineSlide | null = null
  const push = (): void => {
    if (current) slides.push(current)
  }
  for (const line of raw.split(/\r?\n/)) {
    const heading = /^(#{1,6})\s+(.*)$/.exec(line)
    if (heading) {
      const depth = heading[1]!.length
      const text = heading[2]!.trim()
      if (depth === 1) {
        push()
        current = { ...(text ? { title: text } : {}), paragraphs: [] }
      } else if (current && text) {
        current.paragraphs.push({ text, bold: true })
      }
      continue
    }
    const bullet = /^(\s*)[-*]\s+(.*)$/.exec(line)
    if (bullet) {
      current ??= { paragraphs: [] }
      const level = Math.min(Math.floor(bullet[1]!.length / 2), 4)
      current.paragraphs.push({ text: bullet[2]!, bullet: 'char', ...(level ? { level } : {}) })
      continue
    }
    const numbered = /^(\s*)\d+[.)]\s+(.*)$/.exec(line)
    if (numbered) {
      current ??= { paragraphs: [] }
      const level = Math.min(Math.floor(numbered[1]!.length / 2), 4)
      current.paragraphs.push({ text: numbered[2]!, bullet: 'number', ...(level ? { level } : {}) })
      continue
    }
    const text = line.trim()
    if (!text) continue
    current ??= { paragraphs: [] }
    current.paragraphs.push({ text })
  }
  push()
  return slides
}

export function outlineToOps(slides: OutlineSlide[]): Op[] {
  if (slides.length === 0) {
    throw new Error('outline produced no slides — add at least one "# Slide title" (or JSON entry)')
  }
  if (slides.length > MAX_OUTLINE_SLIDES) {
    throw new Error(`outline has ${slides.length} slides; the limit is ${MAX_OUTLINE_SLIDES}`)
  }
  const createPages: Op[] = []
  for (let index = 1; index < slides.length; index++) {
    createPages.push({ op: 'addBlankSlide', target: { slide: index - 1 } })
  }
  const fillPages: Op[] = []
  slides.forEach((slide, index) => {
    if (slide.title) {
      fillPages.push({
        op: 'addElement',
        target: { slide: index },
        kind: 'textbox',
        offset: { ...TITLE },
        paragraphs: [{ runs: [{ text: slide.title, bold: true, fontSize: 36 }], align: 'left' }],
        bodyPr: { autoFit: 'shrink' },
      })
    }
    if (slide.paragraphs.length) {
      fillPages.push({
        op: 'addElement',
        target: { slide: index },
        kind: 'textbox',
        offset: { ...BODY },
        paragraphs: slide.paragraphs.map(bodyParagraph),
        bodyPr: { autoFit: 'shrink' },
      })
    }
  })
  return [...createPages, ...fillPages]
}

function bodyParagraph(p: OutlineParagraph): Record<string, unknown> {
  const runs = [{ text: p.text, fontSize: 20, ...(p.bold ? { bold: true } : {}) }]
  if (!p.bullet) {
    return { runs, ...(p.bold ? {} : { align: 'left' }) }
  }
  const level = p.level ?? 0
  return {
    runs,
    bullet:
      p.bullet === 'number'
        ? { type: 'number', numType: 'arabicPeriod' }
        : { type: 'char', char: '•' },
    marL: BULLET_STEP * (level + 1),
    indent: -BULLET_STEP,
    ...(level ? { level } : {}),
  }
}
