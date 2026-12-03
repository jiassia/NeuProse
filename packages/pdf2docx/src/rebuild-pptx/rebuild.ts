import { rectHeight, rectWidth, type Rect } from '../geometry'
import type { ImageBlock, IrPage, TextBlock } from '../ir'
import {
  addElement,
  addPicture,
  appendRawElements,
  buildTableGridXml,
  createBlankPptx,
  insertBlankSlide,
  openPptx,
  savePptx,
  setSlideSize,
  type OpenedPptx,
  type Slide,
} from '../../../pptx-engine/src/index'
import { tableGridOptions, type PageMapper } from './table'
import { textBlockParagraph } from './text'

const EMU_PER_PT = 12700

const WRAP_PAD_RATIO = 0.04
const WRAP_PAD_MIN_PT = 4

const ROUND_RECT_ADJ_FULL = 100000
const ROUND_RECT_ADJ_MAX = 50000

const FALLBACK_W_PT = 720
const FALLBACK_H_PT = 540

function pageMapper(page: IrPage, deckWPt: number, deckHPt: number): PageMapper {
  const s = Math.min(deckWPt / Math.max(1, page.widthPt), deckHPt / Math.max(1, page.heightPt))
  const ox = (deckWPt - page.widthPt * s) / 2
  const oy = (deckHPt - page.heightPt * s) / 2
  return {
    scale: s,
    len: (pt) => Math.round(pt * s * EMU_PER_PT),
    rect: (box: Rect) => ({
      x: Math.round((ox + box.x0 * s) * EMU_PER_PT),
      y: Math.round((oy + (page.heightPt - box.y1) * s) * EMU_PER_PT),
      cx: Math.max(1, Math.round(rectWidth(box) * s * EMU_PER_PT)),
      cy: Math.max(1, Math.round(rectHeight(box) * s * EMU_PER_PT)),
    }),
  }
}

const extOf = (mime: string): string => (mime === 'image/jpeg' ? 'jpg' : 'png')

function addImageAt(
  opened: OpenedPptx,
  slide: Slide,
  img: { data: Uint8Array; mime: string },
  offset: { x: number; y: number; cx: number; cy: number },
): void {
  addPicture(opened, slide, { bytes: img.data, ext: extOf(img.mime), offset })
}

function addFullPageImage(
  opened: OpenedPptx,
  slide: Slide,
  img: { data: Uint8Array; mime: string },
  deckWPt: number,
  deckHPt: number,
): void {
  addImageAt(opened, slide, img, {
    x: 0,
    y: 0,
    cx: Math.round(deckWPt * EMU_PER_PT),
    cy: Math.round(deckHPt * EMU_PER_PT),
  })
}

function addTextBlock(slide: Slide, block: TextBlock, m: PageMapper): void {
  if (block.lines.length > 0) {
    const widthPt = Math.max(1, rectWidth(block.box)) * m.scale
    const padPt = Math.max(WRAP_PAD_MIN_PT, widthPt * WRAP_PAD_RATIO)
    const offset = m.rect(block.box)
    const padEmu = Math.round(padPt * EMU_PER_PT)
    if (block.align === 'center') offset.x -= Math.round(padEmu / 2)
    else if (block.align === 'right') offset.x -= padEmu
    offset.cx += padEmu
    addElement(slide, {
      kind: 'textbox',
      offset,
      paragraphs: [textBlockParagraph(block, m.scale)],
      bodyPr: { wrap: 'none', anchor: 't', insetsEmu: { l: 0, t: 0, r: 0, b: 0 } },
    })
  }
  if (block.border) addDecorBorder(slide, block, m)
}

function addDecorBorder(slide: Slide, block: TextBlock, m: PageMapper): void {
  const b = block.border!
  const box = block.box
  let rect: Rect
  if (b.side === 'left') {
    const x1 = box.x0 - b.spacePt
    rect = { x0: x1 - b.widthPt, x1, y0: box.y0, y1: box.y1 }
  } else {
    const x0 = box.x0 + (b.indentLeftPt ?? 0)
    const x1 = box.x1 - (b.indentRightPt ?? 0)
    const y = b.side === 'top' ? box.y1 + b.spacePt : box.y0 - b.spacePt
    rect = { x0, x1: Math.max(x0 + 1, x1), y0: y - b.widthPt / 2, y1: y + b.widthPt / 2 }
  }
  addElement(slide, { kind: 'rect', offset: m.rect(rect), fillColor: `#${b.color}` })
}

function emitPage(
  opened: OpenedPptx,
  slideIndex: number,
  page: IrPage,
  deckWPt: number,
  deckHPt: number,
): void {

  const slideAt = (): Slide => opened.deck.slides[slideIndex]!
  const m = pageMapper(page, deckWPt, deckHPt)

  if (page.scanned || page.degraded) {
    if (page.render) addFullPageImage(opened, slideAt(), page.render, deckWPt, deckHPt)
    return
  }

  if (page.bgColor) {
    addElement(slideAt(), {
      kind: 'rect',
      offset: {
        x: 0,
        y: 0,
        cx: Math.round(deckWPt * EMU_PER_PT),
        cy: Math.round(deckHPt * EMU_PER_PT),
      },
      fillColor: `#${page.bgColor}`,
    })
  }
  if (page.bgRender) addFullPageImage(opened, slideAt(), page.bgRender, deckWPt, deckHPt)

  const isBehind = (b: ImageBlock): boolean => b.float?.wrap === 'behind'

  type Underlay = { z: number; seq: number; ord: number; paint: () => void }
  const underlays: Underlay[] = []
  let ord = 0
  for (const panel of page.bgPanels ?? []) {
    underlays.push({
      z: panel.z ?? 0,
      seq: 0,
      ord: ord++,
      paint: () => addImageAt(opened, slideAt(), panel, m.rect(panel.box)),
    })
  }
  for (const decor of page.decorImages ?? []) {
    underlays.push({
      z: decor.z ?? 0,
      seq: 0,
      ord: ord++,
      paint: () => addImageAt(opened, slideAt(), decor, m.rect(decor.box)),
    })
  }
  for (const img of page.blocks.filter((b): b is ImageBlock => b.kind === 'image' && isBehind(b))) {
    underlays.push({
      z: img.z ?? 0,
      seq: 0,
      ord: ord++,
      paint: () => addImageAt(opened, slideAt(), img, m.rect(img.box)),
    })
  }
  for (const fill of page.shapes?.fills ?? []) {

    const alphaHex =
      fill.alpha !== undefined ? Math.round(fill.alpha).toString(16).padStart(2, '0') : ''
    underlays.push({
      z: fill.z ?? 0,
      seq: fill.seq ?? 0,
      ord: ord++,
      paint: () =>
        addElement(slideAt(), {
          kind: 'rect',
          offset: m.rect(fill.box),
          fillColor: `#${fill.color}${alphaHex}`,
        }),
    })
  }

  for (const fill of page.shapes?.curvedFills ?? []) {
    const alphaHex =
      fill.alpha !== undefined ? Math.round(fill.alpha).toString(16).padStart(2, '0') : ''
    const geometry = fill.geometry ?? 'roundRect'
    const shortPt = Math.max(1, Math.min(rectWidth(fill.box), rectHeight(fill.box)))
    const adj =
      geometry === 'roundRect' && fill.cornerRadiusPt !== undefined
        ? {
            adjustments: {
              adj: Math.round(
                Math.min(ROUND_RECT_ADJ_MAX, (fill.cornerRadiusPt / shortPt) * ROUND_RECT_ADJ_FULL),
              ),
            },
          }
        : {}
    underlays.push({
      z: fill.z ?? 0,
      seq: fill.seq ?? 0,
      ord: ord++,
      paint: () =>
        addElement(slideAt(), {
          kind: geometry,
          offset: m.rect(fill.box),
          fillColor: `#${fill.color}${alphaHex}`,
          ...adj,
        }),
    })
  }
  underlays.sort((a, b) => a.z - b.z || a.seq - b.seq || a.ord - b.ord)
  for (const u of underlays) u.paint()

  for (const block of page.blocks) {
    if (block.kind === 'image') {
      if (!isBehind(block)) addImageAt(opened, slideAt(), block, m.rect(block.box))
    } else if (block.kind === 'table') {
      const xml = buildTableGridXml(slideAt(), tableGridOptions(block, m))
      appendRawElements(opened, slideIndex, [xml])
    } else {
      addTextBlock(slideAt(), block, m)
    }
  }

  for (const note of page.footnotes ?? []) {
    for (const block of note.blocks) addTextBlock(slideAt(), block, m)
  }
}

export async function rebuildPptx(pages: IrPage[]): Promise<Uint8Array> {
  const opened = await openPptx(await createBlankPptx())
  const deckWPt = pages[0]?.widthPt ?? FALLBACK_W_PT
  const deckHPt = pages[0]?.heightPt ?? FALLBACK_H_PT
  setSlideSize(opened, Math.round(deckWPt * EMU_PER_PT), Math.round(deckHPt * EMU_PER_PT))

  for (let i = 1; i < pages.length; i++) insertBlankSlide(opened, i - 1)
  for (const [i, page] of pages.entries()) emitPage(opened, i, page, deckWPt, deckHPt)
  return savePptx(opened)
}
