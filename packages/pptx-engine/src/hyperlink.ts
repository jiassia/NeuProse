import type { GroupElement, Slide } from './types'
import { escapeXmlAttr, maxRelationshipIdNumber } from './xml-utils'
import { sliceGroupChildXmls } from './parse'
import { relsPathFor, resolveTarget } from './zip'
import { cleanupSupersededSlideResources } from './resource-cleanup'
import { materializeSlide, patchedElementXml, patchSlideXml, type OpenedPptx } from './index'
import { namedActionAttr, namedActionOf, type NamedAction } from './named-action'
import { unescapeXml } from './notes'

const HYPERLINK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const SLIDE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
const SLDJUMP_ACTION = 'ppaction://hlinksldjump'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

export type LinkTarget =
  | { kind: 'url'; url: string; tooltip?: string }
  | { kind: 'slide'; slideIndex: number; tooltip?: string }
  | { kind: 'action'; action: NamedAction; tooltip?: string }

const EMPTY_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'

function appendRel(
  opened: OpenedPptx,
  slide: Slide,
  type: string,
  target: string,
  external: boolean,
): string {
  const { archive } = opened
  const relsPath = relsPathFor(slide.path)
  const rels = archive.readText(relsPath) ?? EMPTY_RELS
  const maxRid = maxRelationshipIdNumber(rels)
  const rid = `rId${maxRid + 1}`
  const mode = external ? ' TargetMode="External"' : ''
  const relXml = `<Relationship Id="${rid}" Type="${type}" Target="${escapeXmlAttr(target)}"${mode}/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )
  return rid
}

function tooltipOf(tag: string | undefined): string | undefined {
  if (!tag) return undefined
  const raw = /\btooltip=(?:"([^"]*)"|'([^']*)')/.exec(tag)?.slice(1, 3).find(Boolean)
  return raw === undefined ? undefined : unescapeXml(raw)
}

function stripHlink(xml: string): string {
  return xml.replace(/<a:hlinkClick\b[^>]*\/>|<a:hlinkClick\b[^>]*>[\s\S]*?<\/a:hlinkClick>/, '')
}

export function setElementLink(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  target: LinkTarget | null,
): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el) return null

  const previousXml = patchSlideXml(slide)
  const existingXml = patchedElementXml(el)
  let xml = stripHlink(existingXml)

  if (target) {
    let hlink: string

    const tooltip = target.tooltip ?? tooltipOf(/<a:hlinkClick\b[^>]*>/.exec(existingXml)?.[0])
    const tip = tooltip ? ` tooltip="${escapeXmlAttr(tooltip)}"` : ''
    if (target.kind === 'url') {
      const rid = appendRel(opened, slide, HYPERLINK_REL_TYPE, target.url, true)
      hlink = `<a:hlinkClick xmlns:r="${R_NS}" r:id="${rid}"${tip}/>`
    } else if (target.kind === 'action') {
      hlink = `<a:hlinkClick xmlns:r="${R_NS}" r:id="" action="${namedActionAttr(target.action)}"${tip}/>`
    } else {
      const dst = opened.deck.slides[target.slideIndex]
      if (!dst) return null

      const fileName = dst.path.split('/').pop()!
      const rid = appendRel(opened, slide, SLIDE_REL_TYPE, fileName, false)
      hlink = `<a:hlinkClick xmlns:r="${R_NS}" r:id="${rid}" action="${SLDJUMP_ACTION}"${tip}/>`
    }

    const cNvPr = /<p:cNvPr\b((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/.exec(xml)
    if (!cNvPr) return null
    if (cNvPr[2] === '/') {

      xml =
        xml.slice(0, cNvPr.index) +
        `<p:cNvPr${cNvPr[1]}>${hlink}</p:cNvPr>` +
        xml.slice(cNvPr.index + cNvPr[0].length)
    } else {
      const at = cNvPr.index + cNvPr[0].length
      xml = xml.slice(0, at) + hlink + xml.slice(at)
    }
  }

  el.anchor = { ...el.anchor, originalXml: xml }

  el.dirty = false
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return materializeSlide(opened, slideIndex)
}

export function decodeRunLink(s: string): LinkTarget | null {
  const m = /^slide:(\d+)$/.exec(s)
  if (m) return { kind: 'slide', slideIndex: Number(m[1]) }
  const a = /^action:(\w+)$/.exec(s)
  if (a) {
    const action = namedActionOf(namedActionAttr(a[1]!))
    return action ? { kind: 'action', action } : null
  }
  return s ? { kind: 'url', url: s } : null
}

export function encodeRunLink(target: LinkTarget): string {
  if (target.kind === 'slide') return `slide:${target.slideIndex}`
  if (target.kind === 'action') return `action:${target.action}`
  return target.url
}

export function ensureRunLinkRels(
  opened: OpenedPptx,
  slideIndex: number,
  paragraphs: Array<{
    runs: Array<{ hyperlink?: string; hyperlinkRId?: string; hyperlinkAction?: string }>
  }>,
): boolean {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return false
  let changed = false
  for (const p of paragraphs) {
    for (const run of p.runs) {
      if (!run.hyperlink || run.hyperlinkRId !== undefined) continue
      const target = decodeRunLink(run.hyperlink)
      if (!target) continue
      if (target.kind === 'url') {
        run.hyperlinkRId = appendRel(opened, slide, HYPERLINK_REL_TYPE, target.url, true)
        delete run.hyperlinkAction
      } else if (target.kind === 'action') {
        run.hyperlinkRId = ''
        run.hyperlinkAction = namedActionAttr(target.action)
      } else {
        const dst = opened.deck.slides[target.slideIndex]
        if (!dst) continue
        run.hyperlinkRId = appendRel(
          opened,
          slide,
          SLIDE_REL_TYPE,
          dst.path.split('/').pop()!,
          false,
        )
        run.hyperlinkAction = SLDJUMP_ACTION
      }
      changed = true
    }
  }
  return changed
}

export function getRunLinks(
  opened: OpenedPptx,
  slideIndex: number,
): Array<{ elementId: string; paraIndex: number; runIndex: number; target: LinkTarget }> {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return []
  const out: Array<{ elementId: string; paraIndex: number; runIndex: number; target: LinkTarget }> =
    []
  const rels = opened.archive.readRels(slide.path)
  const resolve = (rid: string, tooltip?: string): LinkTarget | null => {
    const rel = rels.get(rid)
    if (!rel) return null
    const tip = tooltip ? { tooltip } : {}
    if (rel.type === HYPERLINK_REL_TYPE) return { kind: 'url', url: rel.target, ...tip }
    if (rel.type === SLIDE_REL_TYPE) {
      const abs = resolveTarget(slide.path, rel.target)
      const idx = opened.deck.slides.findIndex((s) => s.path === abs)
      if (idx >= 0) return { kind: 'slide', slideIndex: idx, ...tip }
    }
    return null
  }
  const walk = (elements: Slide['elements']) => {
    for (const el of elements) {
      if (el.type === 'group') {
        walk((el as GroupElement).children)
        continue
      }
      if ((el.type !== 'text' && el.type !== 'shape') || !('text' in el) || !el.text) continue
      el.text.paragraphs.forEach((p, paraIndex) => {
        p.runs.forEach((run, runIndex) => {
          const action = namedActionOf(run.hyperlinkAction)
          const target: LinkTarget | null = action
            ? {
                kind: 'action',
                action,
                ...(run.hyperlinkTooltip ? { tooltip: run.hyperlinkTooltip } : {}),
              }
            : run.hyperlinkRId
              ? resolve(run.hyperlinkRId, run.hyperlinkTooltip)
              : null
          if (target) out.push({ elementId: el.id, paraIndex, runIndex, target })
        })
      })
    }
  }
  walk(slide.elements)
  return out
}

function resolveLinkInXml(opened: OpenedPptx, slide: Slide, xml: string): LinkTarget | null {
  const tag = /<a:hlinkClick\b[^>]*>/.exec(xml)?.[0]
  if (!tag) return null
  const tooltip = tooltipOf(tag)
  const tip = tooltip ? { tooltip } : {}
  const action = namedActionOf(
    /\baction=(?:"([^"]*)"|'([^']*)')/.exec(tag)?.slice(1, 3).find(Boolean),
  )
  if (action) return { kind: 'action', action, ...tip }
  const m = /\br:id=(?:"(rId\d+)"|'(rId\d+)')/.exec(tag)
  if (!m) return null
  const rel = opened.archive.readRels(slide.path).get(m[1] ?? m[2]!)
  if (!rel) return null
  if (rel.type === HYPERLINK_REL_TYPE) return { kind: 'url', url: rel.target, ...tip }
  if (rel.type === SLIDE_REL_TYPE) {
    const abs = resolveTarget(slide.path, rel.target)
    const idx = opened.deck.slides.findIndex((s) => s.path === abs)
    if (idx >= 0) return { kind: 'slide', slideIndex: idx, ...tip }
  }
  return null
}

export function getElementLink(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
): LinkTarget | null {
  const slide = opened.deck.slides[slideIndex]
  const el = slide?.elements.find((e) => e.id === elementId)
  if (!slide || !el) return null
  return resolveLinkInXml(opened, slide, el.anchor.originalXml)
}

export function getSlideLinks(
  opened: OpenedPptx,
  slideIndex: number,
): Array<{ elementId: string; target: LinkTarget }> {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return []
  const out: Array<{ elementId: string; target: LinkTarget }> = []
  const walk = (elements: Slide['elements'], xmlOf: (i: number) => string) => {
    for (let i = 0; i < elements.length; i++) {
      const el = elements[i]!
      const xml = xmlOf(i)
      if (el.type === 'group') {

        const own = /<p:nvGrpSpPr\b[^>]*>[\s\S]*?<\/p:nvGrpSpPr>/.exec(xml)?.[0] ?? ''
        const target = resolveLinkInXml(opened, slide, own)
        if (target) out.push({ elementId: el.id, target })

        const childXmls = sliceGroupChildXmls(xml)
        walk((el as GroupElement).children, (j) => childXmls[j] ?? '')
        continue
      }
      const target = resolveLinkInXml(opened, slide, xml)
      if (target) out.push({ elementId: el.id, target })
    }
  }
  walk(slide.elements, (i) => slide.elements[i]!.anchor.originalXml)
  return out
}
