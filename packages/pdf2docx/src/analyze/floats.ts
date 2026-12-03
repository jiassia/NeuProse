import {
  intersectArea,
  maxOf,
  minOf,
  overlapRatio,
  rectArea,
  verticalOverlapRatio,
} from '../geometry'
import type { Rect } from '../geometry'
import type { ImageBlock } from '../ir'
import type { LineUnit } from './units'

const SIDE_UNITS_MIN = 2

const CROSSER_MIN_OVERLAP_PT = 8
const CROSSER_UNITS_MIN = 2

const OVER_UNITS_MIN = 2

const SIDE_X_TOL_PT = 2

const TINY_ICON_MAX_PT = 20

const BADGE_MAX_AREA_RATIO = 0.02

const IMAGE_OVERLAP_FLOAT_MIN = 0.6

const PAGE_COVER_FLOAT_MIN = 0.9

const SHADOW_MAX_AREA_RATIO = 3.5

const SHADOW_MIN_WIDTH_SHARE = 0.65

const SHADOW_MAX_CX_OFFSET = 0.15

const SHADOW_MAX_CY_OFFSET = 0.3

const SHADOW_MIN_FONT_PT = 18

const SHADOW_MAX_LINE_STACK = 2.2

export function suppressTextShadowImages(
  images: readonly ImageBlock[],
  units: readonly LineUnit[],
): ImageBlock[] {

  const chars = units.flatMap((u) => u.chars).filter((c) => c.text.trim() !== '' && !c.invisible)
  return images.filter((img) => {
    const w = img.box.x1 - img.box.x0
    const h = img.box.y1 - img.box.y0
    if (w <= 0 || h <= 0) return true
    const inside = chars.filter((c) => {
      const cx = (c.box.x0 + c.box.x1) / 2
      const cy = (c.box.y0 + c.box.y1) / 2
      return cx >= img.box.x0 && cx <= img.box.x1 && cy >= img.box.y0 && cy <= img.box.y1
    })
    if (inside.length < 2) return true
    const union = {
      x0: minOf(inside.map((c) => c.box.x0)),
      y0: minOf(inside.map((c) => c.box.y0)),
      x1: maxOf(inside.map((c) => c.box.x1)),
      y1: maxOf(inside.map((c) => c.box.y1)),
    }
    if (rectArea(img.box) > rectArea(union) * SHADOW_MAX_AREA_RATIO) return true
    const charHeights = inside.map((c) => c.box.y1 - c.box.y0).sort((a, b) => a - b)
    const medianCharH = charHeights[charHeights.length >> 1] ?? 0
    if (medianCharH > 0 && union.y1 - union.y0 > SHADOW_MAX_LINE_STACK * medianCharH) return true
    if (union.x1 - union.x0 < w * SHADOW_MIN_WIDTH_SHARE) return true
    if (
      Math.abs((union.x0 + union.x1) / 2 - (img.box.x0 + img.box.x1) / 2) >
      w * SHADOW_MAX_CX_OFFSET
    )
      return true
    if (
      Math.abs((union.y0 + union.y1) / 2 - (img.box.y0 + img.box.y1) / 2) >
      h * SHADOW_MAX_CY_OFFSET
    )
      return true
    const sizes = inside.map((c) => c.fontSize).sort((a, b) => a - b)
    return (sizes[sizes.length >> 1] ?? 0) < SHADOW_MIN_FONT_PT
  })
}

export interface ClassifiedImages {

  floats: ImageBlock[]
  inline: ImageBlock[]
}

const PAGE_EDGE_BAND_RATIO = 0.12

const EDGE_BAND_FURNITURE_MAX = 2

const UNIT_MIN_FONT_PT = 2.5
const isVisibleUnit = (u: LineUnit): boolean => u.chars.some((c) => c.fontSize >= UNIT_MIN_FONT_PT)

export function classifyFloatImages(
  images: readonly ImageBlock[],
  allUnits: readonly LineUnit[],

  pageAreaPt2?: number,

  pageBox?: Rect,
): ClassifiedImages {
  const floats: ImageBlock[] = []
  const inline: ImageBlock[] = []
  const units = allUnits.filter(isVisibleUnit)

  const bodyLeft = units.length > 0 ? minOf(units.map((u) => u.box.x0)) : 0
  const bodyRight = units.length > 0 ? maxOf(units.map((u) => u.box.x1)) : 0

  for (const img of images) {

    if (img.synthetic) {
      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
      continue
    }
    const over = units.filter((u) => overlapRatio(u.box, img.box) >= 0.8)
    const beside = units.filter(
      (u) =>
        verticalOverlapRatio(u.box, img.box) >= 0.5 &&
        (u.box.x1 <= img.box.x0 + SIDE_X_TOL_PT || u.box.x0 >= img.box.x1 - SIDE_X_TOL_PT),
    )

    if (
      pageBox !== undefined &&
      intersectArea(img.box, pageBox) >= rectArea(pageBox) * PAGE_COVER_FLOAT_MIN
    ) {

      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else if (over.length >= OVER_UNITS_MIN) {
      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else if (
      images.some(
        (other) => other !== img && overlapRatio(img.box, other.box) >= IMAGE_OVERLAP_FLOAT_MIN,
      )
    ) {

      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else if (
      units.filter(
        (u) =>
          verticalOverlapRatio(u.box, img.box) >= 0.5 &&
          Math.min(u.box.x1, img.box.x1) - Math.max(u.box.x0, img.box.x0) >=
            CROSSER_MIN_OVERLAP_PT &&
          overlapRatio(u.box, img.box) < 0.8,
      ).length >= CROSSER_UNITS_MIN
    ) {

      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else if (beside.length >= SIDE_UNITS_MIN) {

      const leftText = beside.filter((u) => u.box.x1 <= img.box.x0 + SIDE_X_TOL_PT).length
      const rightText = beside.length - leftText
      const imgCenter = (img.box.x0 + img.box.x1) / 2
      const wrap =
        leftText > rightText
          ? 'square-right'
          : rightText > leftText
            ? 'square-left'
            : imgCenter > (bodyLeft + bodyRight) / 2
              ? 'square-right'
              : 'square-left'
      img.float = { wrap, xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else if (
      beside.length >= 1 &&
      over.length === 0 &&
      pageAreaPt2 !== undefined &&
      rectArea(img.box) <= pageAreaPt2 * BADGE_MAX_AREA_RATIO
    ) {

      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else if (
      pageBox !== undefined &&
      over.length <= EDGE_BAND_FURNITURE_MAX &&
      beside.length <= EDGE_BAND_FURNITURE_MAX &&
      (img.box.y1 <= pageBox.y0 + PAGE_EDGE_BAND_RATIO * (pageBox.y1 - pageBox.y0) ||
        img.box.y0 >= pageBox.y1 - PAGE_EDGE_BAND_RATIO * (pageBox.y1 - pageBox.y0))
    ) {

      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else if (
      img.box.x1 - img.box.x0 <= TINY_ICON_MAX_PT &&
      img.box.y1 - img.box.y0 <= TINY_ICON_MAX_PT &&
      units.length > 0 &&
      img.box.y1 <= maxOf(units.map((u) => u.box.y1)) &&
      img.box.y0 >= minOf(units.map((u) => u.box.y0))
    ) {

      img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
      floats.push(img)
    } else {
      inline.push(img)
    }
  }

  const sideBySide = (a: ImageBlock, b: ImageBlock): boolean =>
    verticalOverlapRatio(a.box, b.box) >= 0.5 &&
    (a.box.x1 <= b.box.x0 + SIDE_X_TOL_PT || a.box.x0 >= b.box.x1 - SIDE_X_TOL_PT)
  const snapshot = [...inline]
  for (const img of snapshot) {
    if (!snapshot.some((other) => other !== img && sideBySide(img, other))) continue
    img.float = { wrap: 'behind', xOffsetPt: Math.max(0, img.box.x0 - bodyLeft) }
    floats.push(img)
    inline.splice(inline.indexOf(img), 1)
  }
  return { floats, inline }
}
