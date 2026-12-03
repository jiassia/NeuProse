import {
  applyImageWrap,
  resizeAnchoredPictureXml,
  resizeInlinePictureXml,
  swapAnchorWrap,
} from './generate'
import { HF_DRAWING_RE, hfMovablePictureFrag, runPictureAnchorOf } from './parse'
import type { HfPictureEdit, ImageWrap } from './types'

const EMU_PER_PX = 9525

export function patchHfPicturesXml(partXml: string, edits: Record<number, HfPictureEdit>): string {
  let ordinal = -1
  return partXml.replace(HF_DRAWING_RE, (frag) => {
    ordinal++
    const edit = edits[ordinal]
    if (!edit || !hfMovablePictureFrag(frag)) return frag
    let out = frag
    if (edit.posXPx != null || edit.posYPx != null) {

      out = out.replace(/(<wp:anchor\b[^>]*\bsimplePos=")(?:1|true)"/, '$10"')
      out = setAnchorPosition(out, 'H', edit.posXPx)
      out = setAnchorPosition(out, 'V', edit.posYPx)
    }
    return resizeAnchoredPictureXml(out, edit.widthPx, edit.heightPx)
  })
}

function setAnchorPosition(xml: string, axis: 'H' | 'V', px: number | undefined): string {
  if (px == null) return xml
  const emu = Math.round(px * EMU_PER_PX)
  const el = `<wp:position${axis} relativeFrom="page"><wp:posOffset>${emu}</wp:posOffset></wp:position${axis}>`
  const existing = new RegExp(`<wp:position${axis}\\b[\\s\\S]*?</wp:position${axis}>`)
  if (existing.test(xml)) return xml.replace(existing, el)

  const follows =
    (axis === 'V' ? /<wp:positionH\b[\s\S]*?<\/wp:positionH>/.exec(xml) : null) ??
    /<wp:simplePos\b[^>]*\/>|<wp:simplePos\b[\s\S]*?<\/wp:simplePos>/.exec(xml) ??
    /<wp:anchor\b[^>]*>/.exec(xml)
  if (!follows) return xml
  const end = follows.index + follows[0].length
  return xml.slice(0, end) + el + xml.slice(end)
}

export interface RunPictureGeometry {
  widthPx?: number | null
  heightPx?: number | null
  wrap?: ImageWrap | null
  offsetXEmu?: number | null
  offsetYEmu?: number | null
  relH?: 'page' | 'margin' | null
  relV?: 'page' | 'margin' | 'line' | null
  lineCenterV?: boolean | null
}

export function patchRunPictureXml(xml: string, next: RunPictureGeometry): string {
  if (!/<wp:(?:inline|anchor)[\s>]/.test(xml)) return xml
  const cur = runPictureAnchorOf(xml)
  const wrap = next.wrap ?? null
  const x = next.offsetXEmu ?? null
  const y = next.offsetYEmu ?? null
  let out = xml
  const curWrap = cur.wrap ?? null
  if (wrap !== curWrap) {
    if (!wrap || !/<wp:anchor[\s>]/.test(out)) {

      const placed = x != null || y != null
      out = applyImageWrap(out, wrap, placed ? { x: x ?? 0, y: y ?? 0 } : undefined)
      return resize(out, next)
    }

    if (wrapKind(wrap) !== wrapKind(curWrap)) out = swapAnchorWrap(out, wrap)
    const side = wrapSide(wrap)
    if (x == null && side && side !== wrapSide(curWrap)) {
      out = out.replace(
        /<wp:positionH\b[\s\S]*?<\/wp:positionH>/,
        `<wp:positionH relativeFrom="column"><wp:align>${side}</wp:align></wp:positionH>`,
      )
    }
  }
  if (wrap && /<wp:anchor[\s>]/.test(out)) {
    const relH = next.relH ?? null
    const relV = next.relV ?? null
    if (x != null && (x !== (cur.offsetXEmu ?? null) || relH !== (cur.relH ?? null))) {
      out = out.replace(
        /<wp:positionH\b[\s\S]*?<\/wp:positionH>/,
        `<wp:positionH relativeFrom="${relH ?? 'column'}"><wp:posOffset>${Math.round(x)}</wp:posOffset></wp:positionH>`,
      )
    }
    if (
      y != null &&
      (y !== (cur.offsetYEmu ?? null) ||
        relV !== (cur.relV ?? null) ||
        !!next.lineCenterV !== !!cur.lineCenterV)
    ) {
      out = out.replace(
        /<wp:positionV\b[\s\S]*?<\/wp:positionV>/,
        `<wp:positionV relativeFrom="${relV ?? 'paragraph'}"><wp:posOffset>${Math.round(y)}</wp:posOffset></wp:positionV>`,
      )
    }
  }
  return resize(out, next)
}

const wrapKind = (wrap: ImageWrap | null): string | null =>
  wrap ? wrap.replace(/-(?:left|right)$/, '') : null

const wrapSide = (wrap: ImageWrap | null): 'left' | 'right' | null =>
  (/-(left|right)$/.exec(wrap ?? '')?.[1] as 'left' | 'right' | undefined) ?? null

function resize(xml: string, next: RunPictureGeometry): string {
  const w = Number(next.widthPx)
  const h = Number(next.heightPx)
  if (!(w > 0) || !(h > 0)) return xml
  return /<wp:anchor[\s>]/.test(xml)
    ? resizeAnchoredPictureXml(xml, w, h)
    : resizeInlinePictureXml(xml, w, h)
}
