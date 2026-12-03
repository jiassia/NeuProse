import { NAMED_ACTIONS } from '@neuprose/pptx-engine'
import {
  elementDurableId,
  groupChildDurableId,
  listMasterParts,
  matchesElementRef,
  parseMasterPart,
  slideDurableId,
} from '@neuprose/pptx-engine'
export { elementDurableId, matchesElementRef, slideDurableId }
import type { OpenedPptx, Slide, SlideElement } from '@neuprose/pptx-engine'

export class GuidedError extends Error {}

export function requireHexColor(value: unknown, opName: string, field: string): void {
  if (typeof value !== 'string' || !/^#?[0-9A-Fa-f]{6}(?:[0-9A-Fa-f]{2})?$/.test(value.trim())) {
    throw new GuidedError(
      `op "${opName}": "${field}" must be a hex color "#RRGGBB" (or "#RRGGBBAA"), got ${JSON.stringify(value)}.`,
    )
  }
}




// eslint-disable-next-line no-control-regex -- the forbidden chars are the subject
const XML_INVALID_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|\p{Cs}/u

export function assertXmlSafeStrings(op: Op): void {
  const walk = (value: unknown, path: string): void => {
    if (typeof value === 'string') {
      if (XML_INVALID_RE.test(value)) {
        throw new GuidedError(
          `op "${op.op}": "${path}" contains characters XML 1.0 forbids (control chars like \\u000B or a lone surrogate) — ` +
            `strip them first (PDF-extracted text often carries \\u000B; replace it with \\n).`,
        )
      }
      return
    }
    if (Array.isArray(value)) {
      value.forEach((v, i) => walk(v, `${path}[${i}]`))
      return
    }
    if (value && typeof value === 'object' && !ArrayBuffer.isView(value)) {
      for (const [k, v] of Object.entries(value)) walk(v, path ? `${path}.${k}` : k)
    }
  }
  for (const [k, v] of Object.entries(op)) {
    if (k !== 'op') walk(v, k)
  }
}

export function requireFinite(
  value: unknown,
  opName: string,
  field: string,
): asserts value is number {
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    throw new GuidedError(`op "${opName}": "${field}" must be a finite number.`)
  }
}

const DATA_URL_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
  'image/webp': 'webp',
  'image/tiff': 'tif',
  'video/mp4': 'mp4',
  'video/quicktime': 'mov',
  'video/webm': 'webm',
  'audio/mpeg': 'mp3',
  'audio/wav': 'wav',
  'audio/mp4': 'm4a',
}

export function dataUrlExt(value: unknown): string | null {
  if (typeof value !== 'string' || !value.startsWith('data:')) return null
  const semi = value.indexOf(';')
  const comma = value.indexOf(',')
  const end = semi > 0 && (comma < 0 || semi < comma) ? semi : comma
  if (end < 0) return null
  return DATA_URL_EXT[value.slice(5, end)] ?? null
}

export function coerceBytes(value: unknown, opName: string, field: string): Uint8Array {
  if (value instanceof Uint8Array && value.length > 0) return value
  if (typeof value === 'string' && value) {
    const b64 = (value.startsWith('data:') ? value.slice(value.indexOf(',') + 1) : value).replace(
      /\s+/g,
      '',
    )
    if (/^[A-Za-z0-9+/]+={0,2}$/.test(b64)) {
      const buf = Buffer.from(b64, 'base64')
      if (buf.length > 0) return new Uint8Array(buf)
    }
  }
  throw new GuidedError(
    `op "${opName}" needs "${field}": image/media bytes (base64 string, data URL, or Uint8Array).`,
  )
}

export function requireGradientStops(stops: unknown, opName: string): void {
  if (!Array.isArray(stops) || stops.length < 2) {
    throw new GuidedError(`op "${opName}": a gradient needs "stops": at least two {pos, color}.`)
  }
  for (const s of stops as Array<{ pos?: unknown; color?: unknown }>) {
    requireFinite(s?.pos, opName, 'stops[].pos')
    if (s.pos < 0 || s.pos > 1) {
      throw new GuidedError(`op "${opName}": "stops[].pos" must be a fraction 0..1.`)
    }
    requireHexColor(s?.color, opName, 'stops[].color')
  }
}

export interface OpTarget {

  slide?: number | string

  part?: string

  el?: string
}

export interface Op {
  op: string
  target?: OpTarget
  [key: string]: unknown
}

export interface OpRecord {
  op: Op
  before?: unknown
  after?: unknown

  created?: string[]

  slideId?: string
}

export interface OpContext {
  opened: OpenedPptx

  parts: Map<string, Slide>

  touchedParts: Set<string>
}

export interface OpDef {
  name: string

  validate(op: Op, ctx: OpContext): void

  apply(op: Op, ctx: OpContext): OpRecord
}

const REGISTRY = new Map<string, OpDef>()

export function register(def: OpDef): void {
  REGISTRY.set(def.name, def)
}

export function lookup(name: string): OpDef {
  const def = REGISTRY.get(name)
  if (!def) {
    throw new GuidedError(
      `unknown op "${name}". Supported ops: [${[...REGISTRY.keys()].join(', ')}].`,
    )
  }
  return def
}

export function opNames(): string[] {
  return [...REGISTRY.keys()]
}

function resolvePart(ctx: OpContext, op: Op, part: string): Slide {
  let slide = ctx.parts.get(part)
  if (!slide) {
    const known = listMasterParts(ctx.opened.archive)
    if (!known.some((p) => p.partPath === part)) {
      throw new GuidedError(
        `op "${op.op}": no master/layout part "${part}". Available: [${known.map((p) => p.partPath).join(', ')}].`,
      )
    }
    const parsed = parseMasterPart(ctx.opened.archive, part)
    if (!parsed) {
      throw new GuidedError(`op "${op.op}": part "${part}" could not be parsed.`)
    }
    slide = parsed
    ctx.parts.set(part, slide)
  }
  ctx.touchedParts.add(part)
  return slide
}

export interface ResolveOpts {
  types?: SlideElement['type'][]

  allowPart?: boolean
}

export function resolveSlide(
  ctx: OpContext,
  op: Op,
  opts: ResolveOpts = {},
): { index: number; slide: Slide } {
  const part = op.target?.part
  if (typeof part === 'string' && part) {
    if (!opts.allowPart) {
      throw new GuidedError(
        `op "${op.op}" cannot target a master/layout part — address a slide via target.slide.`,
      )
    }
    return { index: -1, slide: resolvePart(ctx, op, part) }
  }
  const ref = op.target?.slide
  const slides = ctx.opened.deck.slides
  if (typeof ref === 'string') {
    const index = slides.findIndex((s) => slideDurableId(s) === ref)
    if (index < 0) {
      throw new GuidedError(
        `op "${op.op}": no slide "${ref}". Available: [${slides.map(slideDurableId).join(', ')}].`,
      )
    }
    return { index, slide: slides[index]! }
  }
  if (typeof ref !== 'number') {
    throw new GuidedError(
      `op "${op.op}" needs target.slide (a 0-based index or a durable "s_<n>" id; this deck has ${slides.length} slide(s)).`,
    )
  }
  const slide = slides[ref]
  if (!slide) {
    throw new GuidedError(
      `op "${op.op}": slide index ${ref} is out of range (0-${slides.length - 1}).`,
    )
  }
  return { index: ref, slide }
}

export function resolveElement(
  ctx: OpContext,
  op: Op,
  opts: ResolveOpts = {},
): { index: number; slide: Slide; el: SlideElement } {
  const { index, slide } = resolveSlide(ctx, op, opts)
  const where = op.target?.part ? `part "${op.target.part}"` : `slide ${index}`
  const id = op.target?.el
  if (typeof id !== 'string' || !id) {
    throw new GuidedError(`op "${op.op}" needs target.el (an element id on ${where}).`)
  }
  const el = slide.elements.find((x) => matchesElementRef(x, id))
  if (!el) {
    const available = slide.elements
      .map((x) => {
        const durable = elementDurableId(x)
        return durable ? `${x.id} (${durable})` : x.id
      })
      .join(', ')
    throw new GuidedError(
      `op "${op.op}": no element "${id}" on ${where}. Available: [${available}].`,
    )
  }
  if (opts.types && !opts.types.includes(el.type)) {
    throw new GuidedError(
      `op "${op.op}" targets a ${el.type} element — it only works on ${opts.types.join('/')} elements.`,
    )
  }
  return { index, slide, el }
}

export function resolveGroup(op: Op, slideIdx: number, groups: SlideElement[]): string {
  const groupId = op.group
  if (typeof groupId !== 'string' || !groupId) {
    throw new GuidedError(`op "${op.op}": "group" must be the group element's id.`)
  }
  const grp = groups.find((g) => g.type === 'group' && matchesElementRef(g, groupId))
  if (!grp) {
    const available = groups
      .filter((g) => g.type === 'group')
      .map((g) => {
        const durable = elementDurableId(g)
        return durable ? `${g.id} (${durable})` : g.id
      })
    throw new GuidedError(
      `op "${op.op}": no group "${groupId}" on slide ${slideIdx}. Available groups: [${available.join(', ')}].`,
    )
  }
  return grp.id
}

export function resolveGroupChildId(slide: Slide, groupId: string, ref: string): string {
  const grp = slide.elements.find((x) => x.id === groupId && x.type === 'group')
  const children = (grp as { children?: SlideElement[] } | undefined)?.children
  const child = children?.find(
    (c) =>
      c.id === ref ||
      (grp && groupChildDurableId(grp, c) === ref) ||

      elementDurableId(c) === ref,
  )
  return child ? child.id : ref
}

export function requireLinkTarget(opName: string, link: unknown, field = 'link'): void {
  if (link === null) return
  const l = link as
    { kind?: unknown; url?: unknown; slideIndex?: unknown; action?: unknown } | undefined
  const usage = `op "${opName}" "${field}" must be {kind:"url",url}, {kind:"slide",slideIndex}, {kind:"action",action} or null.`
  if (!l || typeof l !== 'object') throw new GuidedError(usage)
  if (l.kind === 'url') {
    if (typeof l.url !== 'string' || !l.url) throw new GuidedError(usage)
  } else if (l.kind === 'slide') {
    if (!Number.isInteger(l.slideIndex) || (l.slideIndex as number) < 0)
      throw new GuidedError(usage)
  } else if (l.kind === 'action') {
    if (!(NAMED_ACTIONS as readonly unknown[]).includes(l.action)) {
      throw new GuidedError(
        `op "${opName}" "${field}.action" must be one of ${NAMED_ACTIONS.join(', ')} (got ${JSON.stringify(l.action)}).`,
      )
    }
  } else throw new GuidedError(usage)
}
