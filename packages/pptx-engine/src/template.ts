import { isBackgroundLikeElement } from './background-promote'
import { topLevelChildren } from './generate'
import type { OpenedPptx } from './index'
import { EMU_PER_PT } from './parse'
import { scanSlide } from './scan'
import type { Slide, SlideElement, SlideSize } from './types'
import { escapeXmlAttr } from './xml-utils'
import { resolveTarget } from './zip'

export interface TemplateBox {
  x: number
  y: number
  width: number
  height: number
}

type ProtectedKind = 'logo' | 'footer' | 'decoration'

export interface TemplatePageGeometry {
  layoutName?: string
  layoutType?: string
  backgroundColor?: string
  safeArea: TemplateBox
  protectedAreas: { kind: ProtectedKind; box: TemplateBox }[]
  geometryStatus: 'measured' | 'partial'
}

export interface TemplateGeometry {
  canvas: { width: number; height: number }
  pages: TemplatePageGeometry[]
}

const FOOTERS = new Set(['ftr', 'sldNum', 'dt', 'hdr'])
const LOGO_NAME =
  /(?:^|[^\p{L}\p{N}])(?:logo|wordmark|emblem)(?=$|[^\p{L}\p{N}])|校徽|院徽|徽标|徽標|标志|標誌/iu
const FOOTER_NAME = /\b(?:footer|slide[ _-]?number|page[ _-]?number)\b|页脚|頁腳|页码|頁碼/i
const REL_REF = /\br:[\w.-]+\s*=\s*(["'])([^"']*)\1/g

function rootAttribute(tag: string, name: string): string | undefined {
  return new RegExp(`\\s${name}\\s*=\\s*(["'])([^"']*)\\1`).exec(tag)?.[2]
}

function declaredProtection(element: SlideElement): ProtectedKind | undefined {
  const nonVisual = /<p:cNvPr\b[^>]*>/.exec(element.anchor.originalXml)?.[0] ?? ''
  const name = [element.name, element.descr, rootAttribute(nonVisual, 'title')].join(' ')
  if ((element.placeholder && FOOTERS.has(element.placeholder)) || FOOTER_NAME.test(name))
    return 'footer'
  if (LOGO_NAME.test(name)) return 'logo'
  return undefined
}

export function templateElementBounds(element: SlideElement): TemplateBox | undefined {
  const { offset, rot } = element.transform
  if (
    ![offset.x, offset.y, offset.cx, offset.cy, rot].every(Number.isFinite) ||
    offset.cx < 0 ||
    offset.cy < 0 ||
    (offset.cx === 0 && offset.cy === 0)
  )
    return
  const radians = ((rot / 60000) * Math.PI) / 180
  const sin = Math.abs(Math.sin(radians))
  const cos = Math.abs(Math.cos(radians))
  const stroke =
    'stroke' in element && element.stroke?.fill.type !== 'none' ? (element.stroke?.width ?? 0) : 0
  const width = Math.max(1, offset.cx * cos + offset.cy * sin + stroke)
  const height = Math.max(1, offset.cx * sin + offset.cy * cos + stroke)
  return {
    x: (offset.x + (offset.cx - width) / 2) / EMU_PER_PT,
    y: (offset.y + (offset.cy - height) / 2) / EMU_PER_PT,
    width: width / EMU_PER_PT,
    height: height / EMU_PER_PT,
  }
}

function cornerPicture(element: SlideElement, size: SlideSize): boolean {
  if (element.type !== 'picture' || element.media || element.placeholder) return false
  const box = templateElementBounds(element)
  if (!box) return false
  const width = size.cx / EMU_PER_PT
  const height = size.cy / EMU_PER_PT
  return (
    box.x >= 0 &&
    box.y >= 0 &&
    box.width <= width * 0.25 &&
    box.height <= height * 0.18 &&
    Math.min(box.x, width - box.x - box.width) <= width * 0.08 &&
    Math.min(box.y, height - box.y - box.height) <= height * 0.08
  )
}

function ownTemplateElements(slide: Slide, size: SlideSize) {
  return slide.elements.flatMap((element) => {
    if (element.type === 'passthrough' && element.noChip) return []
    const kind = declaredProtection(element)
    if (kind) return [{ element, kind }]
    if (isBackgroundLikeElement(element, size) || cornerPicture(element, size))
      return [{ element, kind: 'decoration' as const }]
    return []
  })
}

const area = (box: TemplateBox) => box.width * box.height
const right = (box: TemplateBox) => box.x + box.width
const bottom = (box: TemplateBox) => box.y + box.height

function intersection(a: TemplateBox, b: TemplateBox): TemplateBox | undefined {
  const x = Math.max(a.x, b.x)
  const y = Math.max(a.y, b.y)
  const width = Math.min(right(a), right(b)) - x
  const height = Math.min(bottom(a), bottom(b)) - y
  return width > 0 && height > 0 ? { x, y, width, height } : undefined
}

function contentArea(
  canvas: TemplateBox,
  protectedAreas: TemplatePageGeometry['protectedAreas'],
): TemplateBox {
  let available = canvas
  // Each cut leaves a single rectangular authoring region disjoint from the previous obstacles.
  for (const { box } of [...protectedAreas].sort((a, b) => area(b.box) - area(a.box))) {
    const overlap = intersection(available, box)
    if (!overlap) continue
    const options = [
      { ...available, width: overlap.x - available.x },
      { ...available, x: right(overlap), width: right(available) - right(overlap) },
      { ...available, height: overlap.y - available.y },
      { ...available, y: bottom(overlap), height: bottom(available) - bottom(overlap) },
    ]
    available = options.reduce((best, candidate) =>
      area(candidate) > area(best) ? candidate : best,
    )
  }
  return available
}

function isBackdrop(
  element: SlideElement,
  size: SlideSize,
  box: TemplateBox,
  canvas: TemplateBox,
): boolean {
  if (isBackgroundLikeElement(element, size)) return true
  // A large master panel with no text provides a fill for content placed above it.
  return (
    (element.type === 'shape' || element.type === 'text') &&
    !!element.fill &&
    element.fill.type !== 'none' &&
    !element.text?.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.text.trim())) &&
    area(box) >= area(canvas) * 0.65
  )
}

function unknownInheritedGeometry(xml: string | null, includeShapes: boolean): boolean {
  if (!xml) return false
  try {
    return scanSlide(xml).elements.some(({ name, start, end }) => {
      const raw = xml.slice(start, end)
      if (/<p:ph\b/.test(raw) || /<p:cNvPr\b[^>]*\bhidden=["'](?:1|true)["']/.test(raw))
        return false
      return includeShapes && (name === 'mc:AlternateContent' || name === 'p:graphicFrame')
    })
  } catch {
    return true
  }
}

/** Measures the visible authored frames carried by each example page. All coordinates are in pt. */
export function readTemplateGeometry(opened: OpenedPptx, pageCount: number): TemplateGeometry {
  const { size, slides } = opened.deck
  const canvas = { width: size.cx / EMU_PER_PT, height: size.cy / EMU_PER_PT }
  const canvasBox = { x: 0, y: 0, ...canvas }
  const examples = slides.slice(0, pageCount).map((slide): TemplatePageGeometry => {
    const layout = slide.layoutPath ? opened.archive.readText(slide.layoutPath) : null
    const master = slide.masterPath ? opened.archive.readText(slide.masterPath) : null
    const layoutTag = /<p:sldLayout\b[^>]*>/.exec(layout ?? '')?.[0] ?? ''
    const layoutName = rootAttribute(/<p:cSld\b[^>]*>/.exec(layout ?? '')?.[0] ?? '', 'name')
    const layoutType = rootAttribute(layoutTag, 'type')
    const masterShown =
      !slide.masterSpHidden &&
      !['0', 'false'].includes(rootAttribute(layoutTag, 'showMasterSp') ?? '')
    let partial =
      !layout ||
      !master ||
      unknownInheritedGeometry(layout, !slide.masterSpHidden) ||
      unknownInheritedGeometry(master, masterShown)
    const protectedAreas: TemplatePageGeometry['protectedAreas'] = []
    const candidates = [
      ...ownTemplateElements(slide, size),
      ...(slide.decorations ?? []).map((element) => ({
        element,
        kind: declaredProtection(element) ?? ('decoration' as const),
      })),
    ]
    for (const { element, kind } of candidates) {
      const measured = templateElementBounds(element)
      if (!measured) {
        partial = true
        continue
      }
      if (kind === 'decoration' && isBackdrop(element, size, measured, canvasBox)) continue
      const box = intersection(canvasBox, measured)
      if (box) protectedAreas.push({ kind, box })
    }
    return {
      ...(layoutName ? { layoutName } : {}),
      ...(layoutType ? { layoutType } : {}),
      ...(slide.background?.type === 'solid' ? { backgroundColor: slide.background.color } : {}),
      safeArea: contentArea(canvasBox, protectedAreas),
      protectedAreas,
      geometryStatus: partial ? 'partial' : 'measured',
    }
  })
  return {
    canvas,
    pages: examples.length
      ? Array.from(
          { length: pageCount },
          (_, index) => examples[Math.min(index, examples.length - 1)]!,
        )
      : [],
  }
}

export function templateSlideElementXml(
  slide: Slide,
  size: SlideSize,
  pageNumber: number,
): string[] {
  return ownTemplateElements(slide, size).map(({ element, kind }) => {
    const xml = element.anchor.originalXml.replace(
      /<a:hlink(?:Click|MouseOver)\b[^>]*(?:\/\s*>|>[\s\S]*?<\/a:hlink(?:Click|MouseOver)>)/g,
      '',
    )
    return kind !== 'footer'
      ? xml
      : xml.replace(/<a:fld\b[^>]*\btype=["']slidenum["'][^>]*>[\s\S]*?<\/a:fld>/g, (field) =>
          field.replace(/<a:t>[\s\S]*?<\/a:t>/, `<a:t>${pageNumber}</a:t>`),
        )
  })
}

export function templateSlideFrame(
  opened: OpenedPptx,
  slide: Slide,
  pageNumber: number,
): { xml: string; relsXml: string } | undefined {
  const { originalXml } = slide
  const root = /<p:sld\b(?:[^"'>]|"[^"]*"|'[^']*')*>/.exec(originalXml)
  const rootEnd = originalXml.lastIndexOf('</p:sld>')
  if (!root || rootEnd < 0) return
  const rootChildren = topLevelChildren(originalXml, root.index + root[0].length, rootEnd)
  const content = rootChildren.find((child) => child.name === 'p:cSld')
  if (!content) return
  const tree = /<p:spTree(?:\s[^>]*)?>/.exec(slide.bodyPrefix)
  if (!tree) return
  const groupProperties = topLevelChildren(
    slide.bodyPrefix,
    tree.index + tree[0].length,
    slide.bodyPrefix.length,
  )
    .filter(({ name }) => name === 'p:nvGrpSpPr' || name === 'p:grpSpPr')
    .map(({ start, end }) => slide.bodyPrefix.slice(start, end))
    .join('')
  const colorMap = rootChildren.find((child) => child.name === 'p:clrMapOvr')
  const rootTag = root[0].replace(/\sshow\s*=\s*(["'])[^"']*\1/g, '')
  const prefix =
    originalXml.slice(0, root.index) +
    rootTag +
    originalXml.slice(root.index + root[0].length, tree.index + tree[0].length) +
    groupProperties
  const xml =
    prefix +
    templateSlideElementXml(slide, opened.deck.size, pageNumber).join('') +
    '</p:spTree></p:cSld>' +
    (colorMap ? originalXml.slice(colorMap.start, colorMap.end) : '') +
    '</p:sld>'
  const references = new Set([...xml.matchAll(REL_REF)].map((match) => match[2]))
  const sourceRels = opened.archive.readRels(slide.path)
  if ([...references].some((id) => id && !sourceRels.has(id))) return
  const rels = [...sourceRels.values()].filter(
    (rel) => rel.type.endsWith('/slideLayout') || references.has(rel.id),
  )
  if (rels.some((rel) => rel.type.endsWith('/slide') || rel.type.endsWith('/notesSlide'))) return
  const relationships = rels.map((rel) => {
    const sameFolder = slide.path.slice(0, slide.path.lastIndexOf('/')) === 'ppt/slides'
    const target =
      sameFolder || rel.targetMode === 'External'
        ? rel.target
        : '/' + resolveTarget(slide.path, rel.target).split('/').map(encodeURIComponent).join('/')
    return (
      `<Relationship Id="${escapeXmlAttr(rel.id)}" Type="${escapeXmlAttr(rel.type)}" Target="${escapeXmlAttr(target)}"` +
      (rel.targetMode ? ` TargetMode="${escapeXmlAttr(rel.targetMode)}"` : '') +
      '/>'
    )
  })
  return {
    xml,
    relsXml:
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      relationships.join('') +
      '</Relationships>',
  }
}
