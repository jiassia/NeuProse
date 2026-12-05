import type { SectionInfo, SectionSettings, TextFlowDirection } from '@neuprose/docx-engine'

import { mirrorShiftPx } from './page-margins'
import { hfHasVariant, hfVariantReservedPx, type HfVariant } from './pagination-hf'
import { columnLineSplits } from './pagination-slices'
import type {
  BlockBox,
  ColumnBlockPlacement,
  PageSlice,
  SectionGeom,
  SectionHfHeights,
  ColumnSplitShape,
} from './pagination-types'

const twipsToPx = (twips: number) => (twips / 1440) * 96

export function sectionPageBox(set: SectionSettings): {
  width: number
  height: number
  contentWidth: number
  headerDist: number
  footerDist: number
} {
  return {
    width: twipsToPx(set.pageWidth),
    height: twipsToPx(set.pageHeight),
    contentWidth: twipsToPx(set.pageWidth - set.marginLeft - set.marginRight),
    headerDist: twipsToPx(set.headerDist ?? 720),
    footerDist: twipsToPx(set.footerDist ?? 720),
  }
}

export function paperWidthPx(sections: SectionInfo[], fallback?: SectionSettings): number {
  const widths = sections.map((s) => twipsToPx(s.settings.pageWidth))
  if (fallback) widths.push(twipsToPx(fallback.pageWidth))
  return widths.length > 0 ? Math.max(...widths) : 0
}

export function pageLeftPx(set: SectionSettings, paperW: number): number {
  return Math.max(0, (paperW - twipsToPx(set.pageWidth)) / 2)
}

export function effectiveTopPx(set: SectionSettings, headerPx: number): number {
  if (set.marginTopFixed) return twipsToPx(set.marginTop)
  const dist = twipsToPx(set.headerDist ?? 720)
  return Math.max(twipsToPx(set.marginTop), headerPx > 0 ? dist + headerPx : 0)
}

export function canvasContentTopPx(
  sections: SectionInfo[],
  section: SectionSettings,
  headerPx: number,
): number {
  return effectiveTopPx(sections[0]?.settings ?? section, headerPx)
}

export function effectiveBottomPx(set: SectionSettings, footerPx: number): number {
  if (set.marginBottomFixed) return twipsToPx(set.marginBottom)
  const dist = twipsToPx(set.footerDist ?? 720)
  return Math.max(twipsToPx(set.marginBottom), footerPx > 0 ? dist + footerPx : 0)
}

export function singleVariantGeomOf(
  set: SectionSettings,
  hf: SectionHfHeights,
): Pick<
  SectionGeom,
  | 'firstContentHeight'
  | 'evenContentHeight'
  | 'marginBottomPx'
  | 'firstMarginBottomPx'
  | 'evenMarginBottomPx'
> {
  const bottom = (variant: HfVariant) =>
    effectiveBottomPx(set, hfVariantReservedPx(hf, variant).footerPx)
  const capacity = (variant: HfVariant) =>
    twipsToPx(set.pageHeight) -
    effectiveTopPx(set, hfVariantReservedPx(hf, variant).headerPx) -
    bottom(variant)
  const base = capacity('default')
  const even = hfHasVariant(hf, 'even') ? capacity('even') : undefined
  return {
    marginBottomPx: bottom('default'),
    ...(hfHasVariant(hf, 'first')
      ? { firstContentHeight: capacity('first'), firstMarginBottomPx: bottom('first') }
      : {}),
    ...(even !== undefined && Math.abs(even - base) > 0.01
      ? { evenContentHeight: even, evenMarginBottomPx: bottom('even') }
      : {}),
  }
}

export function sectionGridPitchPt(s: SectionInfo): number | null {
  const g = s.settings.docGrid
  if (!g || (g.type !== 'lines' && g.type !== 'linesAndChars') || !g.linePitch) return null
  return g.linePitch / 20
}

export function docGridPitchPt(sections: SectionInfo[]): number | null {
  if (sections.length === 0) return null
  let pitch: number | null = null
  for (const s of sections) {
    const p = sectionGridPitchPt(s)
    if (p === null) return null
    if (pitch === null) pitch = p
    else if (pitch !== p) return null
  }
  return pitch
}

export function sectionCharSpacePt(s: SectionInfo): number {
  const g = s.settings.docGrid
  if (!g || g.type !== 'linesAndChars' || !g.charSpace) return 0
  return g.charSpace / 4096
}

export function singleByteCharSpacePt(pt: number, balanced: boolean): number {
  return balanced ? pt / 2 : pt
}

export function docCharSpacePt(sections: SectionInfo[]): number | null {
  if (sections.length === 0) return null
  const v = sectionCharSpacePt(sections[0])
  for (const s of sections) if (sectionCharSpacePt(s) !== v) return null
  return v !== 0 ? v : null
}

const MIN_USABLE_COL_PX = 36

const MIN_BLOCK_WRAP_PX = 72

export function sectionColumns(s: SectionInfo): number {
  const num = Math.max(1, s.settings.columns ?? 1)
  if (num === 1) return 1
  const set = s.settings
  const contentW = twipsToPx(set.pageWidth - set.marginLeft - set.marginRight)
  const gapPx = twipsToPx(set.colSpace ?? 720)
  const even = (contentW - gapPx * (num - 1)) / num
  if (num > 45 || even < MIN_USABLE_COL_PX) return 1
  return num
}

export function sectionColGeom(s: SectionInfo): {
  cols: number

  colWidthPx: number
  gapPx: number
  equalWidth: boolean

  widths: number[]

  gaps: number[]
} {
  const set = s.settings
  const contentW = twipsToPx(set.pageWidth - set.marginLeft - set.marginRight)
  const cols = sectionColumns(s)
  const gapPx = twipsToPx(set.colSpace ?? 720)
  const even = cols > 1 ? (contentW - gapPx * (cols - 1)) / cols : contentW
  let equalWidth = true
  let widths = Array.from({ length: cols }, () => even)
  let gaps = Array.from({ length: Math.max(cols - 1, 0) }, () => gapPx)
  if (cols > 1 && /<w:cols[^>]*w:equalWidth="0"/.test(s.sectPrXml ?? '')) {
    const colsXml = /<w:cols\b[^>]*>([\s\S]*?)<\/w:cols>/.exec(s.sectPrXml ?? '')?.[1] ?? ''
    const list = Array.from(colsXml.matchAll(/<w:col\b([^>]*)\/?>/g), (m) => ({
      w: twipsToPx(parseFloat(/w:w="([\d.]+)"/.exec(m[1])?.[1] ?? '0')),
      space: twipsToPx(parseFloat(/w:space="([\d.]+)"/.exec(m[1])?.[1] ?? '0')),
    }))

    if (list.length === cols && list.every((c) => c.w >= MIN_USABLE_COL_PX)) {
      equalWidth = false
      widths = list.map((c) => c.w)
      gaps = list.slice(0, -1).map((c) => c.space)
    }
  }
  return { cols, gapPx, colWidthPx: widths[0] ?? contentW, equalWidth, widths, gaps }
}

export function sectionBidi(s: SectionInfo): boolean {
  const xml = s.sectPrXml ?? ''
  if (/<w:bidi\b[^>]*w:val="(?:0|false|off)"/i.test(xml)) return false
  return /<w:bidi(?:\s*\/>|\s*>[\s\S]*?<\/w:bidi\s*>|\s+w:val="(?:1|true|on)"[^>]*\/?>)/i.test(xml)
}

export function columnLayoutSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  if (blocks.length === 0) return specs
  const splitOf = new Map<number, ColumnSplitShape & { widthPx: number }>()
  const colWidthsOf = (si: number) => {
    const sec = sections[Math.max(0, Math.min(si, sections.length - 1))]
    if (!sec) return undefined
    const geom = sectionColGeom(sec)
    return geom.cols > 1 ? geom.widths : undefined
  }
  for (const sp of columnLineSplits(blocks, slices, colWidthsOf)) {
    const b = blocks[sp.bi]
    if (!b.el) continue
    const cs = getComputedStyle(b.el)
    const padTop = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.borderTopWidth) || 0)
    const headNarrow = sp.headWidthPx < sp.tailWidthPx

    const tailBottom = sp.tailBottom ?? b.height - (b.spaceAfterPx ?? 0) - (b.footnoteExtraPx ?? 0)
    const edge = sp.shapeY ?? (headNarrow ? sp.cutY - 1 : sp.cutY + 1)
    const rtl = cs.direction === 'rtl'
    splitOf.set(sp.bi, {
      widthPx: Math.max(sp.headWidthPx, sp.tailWidthPx),
      floatPx: Math.abs(sp.headWidthPx - sp.tailWidthPx),
      heightPx: Math.max((headNarrow ? edge : tailBottom) - padTop, 0),
      insetPx: headNarrow ? 0 : Math.max(edge - padTop, 0),
      ...(rtl ? { rtl } : {}),
    })
  }
  type Col = {
    start: number
    end: number
    section: number
    widthPx: number | undefined
    widestPx: number
    dx: number
    dy: number
    natural: boolean
  }
  const cols: Col[] = []
  for (const slice of slices) {
    if (!slice.regions) {
      cols.push({
        start: slice.start,
        end: slice.end,
        section: -1,
        widthPx: undefined,
        widestPx: 0,
        dx: 0,
        dy: 0,
        natural: true,
      })
      continue
    }
    for (const region of slice.regions) {
      const sec = sections[Math.max(0, Math.min(region.section, sections.length - 1))]
      if (!sec) continue
      const geom = sectionColGeom(sec)
      const rtl = geom.cols > 1 && sectionBidi(sec)

      const xs: number[] = []
      let x = 0
      for (let c = 0; c < geom.cols; c++) {
        xs.push(x)
        x += geom.widths[c] + (geom.gaps[c] ?? 0)
      }
      const totalW = x
      const widestPx = Math.max(...geom.widths)
      for (let c = 0; c < region.columns.length; c++) {
        const col = region.columns[c]
        const w = geom.widths[Math.min(c, geom.widths.length - 1)]
        const dx = geom.cols > 1 ? (rtl ? totalW - (xs[c] ?? 0) - w : (xs[c] ?? 0)) : 0
        const dy = region.top - (col.start - slice.start)
        const widthPx = geom.cols > 1 ? w : undefined
        cols.push({
          start: col.start,
          end: col.end,
          section: region.section,
          widthPx,
          widestPx,
          dx,
          dy,

          natural: widthPx === undefined && Math.abs(dx) < 0.01 && Math.abs(dy) < 0.01,
        })
      }
    }
  }
  let bi = 0
  cols.forEach((col, k) => {
    while (bi < blocks.length && blocks[bi].top < col.end - 0.5) {
      const b = blocks[bi]
      const split = splitOf.get(bi)
      bi++
      if (col.natural || !b.el || b.floated) continue
      if (b.top < col.start - 0.5) continue
      let widthPx = col.widthPx
      if (split && widthPx !== undefined) {
        const { widthPx: w, ...shape } = split
        specs.push({
          el: b.el,
          widthPx: blockColumnWidth(b.el, w),
          dx: col.dx,
          dy: col.dy,
          split: shape,
        })
        continue
      }
      if (widthPx !== undefined && isGutter(b.el, widthPx, col.widestPx)) widthPx = col.widestPx
      else if (widthPx !== undefined) {
        const bottom = b.top + b.height - (b.footnoteExtraPx ?? 0) - (b.spaceAfterPx ?? 0)
        for (let j = k + 1; j < cols.length && cols[j].start < bottom - 0.5; j++) {
          const next = cols[j]
          if (next.section !== col.section || next.widthPx === undefined) break
          widthPx = Math.min(widthPx, next.widthPx)
        }
      }
      specs.push({
        el: b.el,
        ...(widthPx !== undefined ? { widthPx: blockColumnWidth(b.el, widthPx) } : {}),
        dx: col.dx,
        dy: col.dy,
      })
    }
  })
  // Word stores a dropped initial in its own paragraph immediately before the
  // text it wraps. Its floated glyph can leave a zero-height box that was not
  // assigned a column. Move the actual editable initial with its successor.
  const initials = new Map<HTMLElement, ColumnBlockPlacement>()
  for (const spec of specs) {
    const initial = spec.el.previousElementSibling
    if (initial?.hasAttribute('data-drop-cap') && /^\P{M}\p{M}*$/u.test(initial.textContent?.trim() ?? '')) {
      const el = initial as HTMLElement
      initials.set(el, { el, dx: spec.dx, dy: spec.dy, widthPx: spec.widthPx })
    }
  }
  if (initials.size) return [...specs.filter(spec => !initials.has(spec.el)), ...initials.values()]
  return specs
}

export interface WidthPassState {
  sig: string
  runs: number

  last: Map<HTMLElement, number>
  prev: Map<HTMLElement, number>

  forced: Map<HTMLElement, number>
}

export const newWidthPassState = (): WidthPassState => ({
  sig: '',
  runs: 0,
  last: new Map(),
  prev: new Map(),
  forced: new Map(),
})

export function resetWidthPassHistory(state: WidthPassState): void {
  state.runs = 0
  state.last = new Map()
  state.prev = new Map()
  state.forced.clear()
}

export function widthPassGate(
  state: WidthPassState,
  specs: ColumnBlockPlacement[],
  maxRuns = 6,
): boolean {
  const pin = () => {
    for (const s of specs) {
      const f = state.forced.get(s.el)
      if (f !== undefined && !s.split && s.widthPx !== undefined && s.widthPx > f) s.widthPx = f
    }
  }
  const snapshot = () => new Map(specs.map((s) => [s.el, Math.round(s.widthPx ?? -1)]))
  const sigOf = (m: Map<HTMLElement, number>) => [...m.values()].join(',')

  const splitSig = () =>
    specs.some((s) => s.split)
      ? `|${specs.map((s) => (s.split ? `${Math.round(s.split.heightPx)}/${Math.round(s.split.insetPx)}` : '')).join(',')}`
      : ''
  pin()
  let cur = snapshot()
  let sig = sigOf(cur)
  if (`${sig}${splitSig()}` === state.sig) {
    state.runs = 0
    return false
  }
  if (cur.size === state.prev.size && sig === sigOf(state.prev)) {
    for (const [el, w] of cur) {
      const before = state.last.get(el)
      if (before !== undefined && before > 0 && w > 0 && before !== w) {
        state.forced.set(el, Math.min(w, before))
      }
    }
    pin()
    cur = snapshot()
    sig = sigOf(cur)
  }
  state.prev = state.last
  state.last = cur
  state.sig = `${sig}${splitSig()}`
  if (state.runs >= maxRuns) return false
  state.runs++
  return true
}

const isTableBlock = (el: HTMLElement) =>
  el.tagName === 'TABLE' || el.getAttribute('data-doc-protected') === 'table'

function blockColumnWidth(el: HTMLElement, colW: number): number {
  return Math.max(0, colW - blockInlineExtraPx(el))
}

function isGutter(el: HTMLElement, colW: number, widestPx: number): boolean {
  return blockColumnWidth(el, colW) < MIN_BLOCK_WRAP_PX && widestPx > colW
}

export function blockInlineExtraPx(el: HTMLElement): number {
  if (isTableBlock(el) || el.style.width) return 0
  const cs = getComputedStyle(el)
  let extra = (parseFloat(cs.marginLeft) || 0) + (parseFloat(cs.marginRight) || 0)
  if (cs.boxSizing !== 'border-box') {
    extra +=
      (parseFloat(cs.paddingLeft) || 0) +
      (parseFloat(cs.paddingRight) || 0) +
      (parseFloat(cs.borderLeftWidth) || 0) +
      (parseFloat(cs.borderRightWidth) || 0)
  }
  return extra
}

export function sectionWidthSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
  paperW = paperWidthPx(sections),
): ColumnBlockPlacement[] {
  const canvasW = geoms[0]?.contentWidth

  const canvasInsetLeftPx = sections[0]?.settings ? twipsToPx(sections[0].settings.marginLeft) : 0
  const differsAt = (i: number): boolean => {
    const g = geoms[i]
    const set = sections[i]?.settings
    if (!g || !set) return false
    const widthDiffers =
      g.contentWidth !== undefined && Math.abs(g.contentWidth - (canvasW ?? 0)) > 0.5
    const insetDiffers = Math.abs(twipsToPx(set.marginLeft) - canvasInsetLeftPx) > 0.5
    return widthDiffers || insetDiffers || pageLeftPx(set, paperW) > 0.5
  }
  if (canvasW === undefined || !geoms.some((_, i) => differsAt(i))) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el || b.floated) continue
    const si = Math.max(0, Math.min(b.section ?? 0, geoms.length - 1))
    const w = geoms[si]?.contentWidth
    if (w === undefined) continue
    const set = sections[si]?.settings
    const spec: ColumnBlockPlacement = {
      el: b.el,

      dx: (set ? twipsToPx(set.marginLeft) : 0) - canvasInsetLeftPx,
      dy: 0,
      pageDx: set ? pageLeftPx(set, paperW) : 0,
      contentWPx: w,
      marginLeftPx: set ? twipsToPx(set.marginLeft) : 0,
      marginRightPx: set ? twipsToPx(set.marginRight) : 0,
    }

    if (!isTableBlock(b.el) && !b.el.style.width) {
      const cs = getComputedStyle(b.el)
      spec.widthPx = w - (parseFloat(cs.marginLeft) || 0) - (parseFloat(cs.marginRight) || 0)
    }
    specs.push(spec)
  }
  return specs
}

export function sectionTopMarginSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
): ColumnBlockPlacement[] {
  const tops = sections.map((s) => (s.settings ? twipsToPx(s.settings.marginTop) : undefined))
  const known = tops.filter((t): t is number => t !== undefined)
  if (known.length === 0 || known.every((t) => Math.abs(t - known[0]) < 0.5)) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el) continue
    const si = Math.max(0, Math.min(b.section ?? 0, tops.length - 1))
    const t = tops[si]
    if (t !== undefined) specs.push({ el: b.el, dx: 0, dy: 0, marginTopPx: t })
  }
  return specs
}

export function sectionPageStartSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
): ColumnBlockPlacement[] {
  const openers = new Set<HTMLElement>()
  for (let i = 1; i < sections.length; i++) {
    const s = sections[i]
    if (s.startType === 'continuous' || s.startType === 'nextColumn') continue
    const first = blocks.find((b) => b.docxIndex === s.firstBlockIndex && b.el)
    if (first?.el) openers.add(first.el)
  }
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i]
    if (!b.el || b.floated) continue
    const prev = i > 0 ? blocks[i - 1] : undefined
    if (b.breakBefore || prev?.breakAfter) openers.add(b.el)
  }
  return [...openers].map((el) => ({ el, dx: 0, dy: 0, sectionPageStart: true }))
}

export function wrapWidthSig(specs: ColumnBlockPlacement[]): string {
  return specs
    .map((s) =>
      s.sectionPageStart
        ? `clear:${s.el.dataset.idx ?? '?'}`
        : `${Math.round(s.widthPx ?? -1)}:${Math.round(s.contentWPx ?? -1)}`,
    )
    .join(',')
}

export function sectionGridPitchSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
): ColumnBlockPlacement[] {
  const pitches = sections.map(sectionGridPitchPt)
  const typed = pitches.filter((p): p is number => p != null)
  if (
    typed.length === 0 ||
    (typed.length === pitches.length && typed.every((p) => p === typed[0]))
  ) {
    return []
  }
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el || b.el.classList.contains('doc-nosnap')) continue
    const si = Math.max(0, Math.min(b.section ?? 0, pitches.length - 1))
    specs.push({ el: b.el, dx: 0, dy: 0, gridPitchPt: pitches[si] ?? 0 })
  }
  return specs
}

export function sectionCharSpaceSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
  balanced = false,
): ColumnBlockPlacement[] {
  const deltas = sections.map(sectionCharSpacePt)
  if (!deltas.some((d) => d !== 0) || deltas.every((d) => d === deltas[0])) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el) continue
    const si = Math.max(0, Math.min(b.section ?? 0, deltas.length - 1))
    const d = deltas[si] ?? 0
    if (d !== 0)
      specs.push({
        el: b.el,
        dx: 0,
        dy: 0,
        charSpacePt: d,
        ...(balanced ? { charSpaceSbPt: singleByteCharSpacePt(d, true) } : {}),
      })
  }
  return specs
}

export function vAlignShiftSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  if (!sections.some((s) => s.settings.vAlign === 'center' || s.settings.vAlign === 'bottom'))
    return specs
  for (const slice of slices) {
    const va = sections[slice.section]?.settings.vAlign
    if (va !== 'center' && va !== 'bottom') continue

    if (slice.regions || geoms[slice.section]?.vertical) continue
    const colH = geoms[slice.section]?.contentHeight ?? 0
    const free = colH - (slice.end - slice.start)
    if (free < 1) continue
    const dy = va === 'center' ? free / 2 : free
    const page: ColumnBlockPlacement[] = []
    let whole = true
    for (const b of blocks) {
      if (b.top + b.height <= slice.start + 0.5) continue
      if (b.top >= slice.end - 0.5) break
      if (b.top < slice.start - 0.5 || b.top + b.height > slice.end + 2) {
        whole = false
        break
      }
      if (!b.el || b.floated) continue
      page.push({ el: b.el, dx: 0, dy })
    }
    if (whole) specs.push(...page)
  }
  return specs
}

export function mirrorMarginSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  fallback: SectionSettings | undefined,
  nums: number[],
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  let bi = 0
  slices.forEach((slice, i) => {
    const set = sections[Math.min(slice.section, sections.length - 1)]?.settings ?? fallback
    const dx = set ? mirrorShiftPx(set, nums[i] ?? i + 1, true) : 0
    while (bi < blocks.length && blocks[bi].top < slice.end - 0.5) {
      const b = blocks[bi++]
      if (Math.abs(dx) < 0.01 || !b.el || b.floated || b.top < slice.start - 0.5) continue
      specs.push({ el: b.el, dx, dy: 0 })
    }
  })
  return specs
}

export function sectionVertical(set: SectionSettings | undefined): TextFlowDirection | undefined {
  const d = set?.textDirection
  return d === 'tbRl' || d === 'tbRlV' || d === 'btLr' ? d : undefined
}

export function verticalBlockShift(
  mode: TextFlowDirection,
  fillWidthPx: number,
  off: number,
  extentPx: number,
): { dx: number; dy: number } {
  return { dx: mode === 'btLr' ? off : fillWidthPx - off - extentPx, dy: 0 - off }
}

export function verticalTextSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  if (!sections.some((s) => sectionVertical(s.settings))) return specs
  let bi = 0
  for (const slice of slices) {
    const si = Math.max(0, Math.min(slice.section, sections.length - 1))
    const mode = sectionVertical(sections[si]?.settings)
    const g = geoms[Math.min(si, geoms.length - 1)]
    const lineLen = g?.contentWidth
    if (!mode || !g || slice.regions || lineLen === undefined) {
      while (bi < blocks.length && blocks[bi].top < slice.end - 0.5) bi++
      continue
    }
    const page: BlockBox[] = []
    while (bi < blocks.length && blocks[bi].top < slice.end - 0.5) {
      const b = blocks[bi++]
      if (b.el && !b.floated && b.top >= slice.start - 0.5) page.push(b)
    }
    const used = slice.end - slice.start
    page.forEach((b, i) => {
      const off = b.top - slice.start
      const next = page[i + 1]
      const marginBottomPx = next
        ? next.top - b.top - lineLen
        : Math.min(used, lineLen) - off - lineLen
      specs.push({
        el: b.el!,

        widthPx: Math.max(0, lineLen - (b.inlineExtraPx ?? blockInlineExtraPx(b.el!))),
        ...verticalBlockShift(mode, g.contentHeight, off, b.height),
        vertical: { mode, marginBottomPx, firstOnPage: i === 0 },
      })
    })
  }
  return specs
}

export function sectionGeoms(
  sections: SectionInfo[],
  hfHeights?: SectionHfHeights[],
  evenOddHf = false,
): SectionGeom[] {
  return sections.map((s, i) => {
    const cols = sectionColumns(s)
    let forceBreak = false
    let colBreakStart = false
    const numberingParity =
      evenOddHf && i > 0 && s.startType === 'nextPage' && s.pageNumberStart !== undefined
        ? s.pageNumberStart % 2 === 0
          ? 'evenPage'
          : 'oddPage'
        : undefined
    if (i > 0) {

      colBreakStart =
        s.startType === 'nextColumn' && cols > 1 && sectionColumns(sections[i - 1]) === cols
      const asContinuous = s.startType === 'continuous' || colBreakStart
      if (!asContinuous) {
        forceBreak = true
      } else {

        const prev = sections[i - 1].settings
        const cur = s.settings
        if (prev.pageWidth !== cur.pageWidth || prev.pageHeight !== cur.pageHeight) {
          forceBreak = true
        }
      }
    }
    const set = s.settings
    const hf = hfHeights?.[i]
    const vertical = sectionVertical(set)
    const hfOf = (variant: HfVariant) =>
      hf ? hfVariantReservedPx(hf, variant) : { headerPx: 0, footerPx: 0 }
    const bodyHOf = (variant: HfVariant) => {
      const { headerPx, footerPx } = hfOf(variant)
      return (
        twipsToPx(set.pageHeight) - effectiveTopPx(set, headerPx) - effectiveBottomPx(set, footerPx)
      )
    }
    const firstBodyH = hf && hfHasVariant(hf, 'first') ? bodyHOf('first') : undefined
    const firstContentHeight = vertical ? undefined : firstBodyH
    const bodyH = bodyHOf('default')
    const evenBodyH = hf && hfHasVariant(hf, 'even') ? bodyHOf('even') : undefined
    const bodyW = twipsToPx(set.pageWidth - set.marginLeft - set.marginRight)
    return {

      contentHeight: vertical ? bodyW : bodyH,
      ...(firstContentHeight !== undefined ? { firstContentHeight } : {}),
      ...(!vertical && evenBodyH !== undefined && Math.abs(evenBodyH - bodyH) > 0.01
        ? { evenContentHeight: evenBodyH }
        : {}),
      ...(vertical && firstBodyH !== undefined ? { firstBodyHeight: firstBodyH } : {}),
      ...(vertical && evenBodyH !== undefined ? { evenBodyHeight: evenBodyH } : {}),
      ...(s.pageNumberStart !== undefined ? { pageNumberStart: s.pageNumberStart } : {}),
      contentWidth: vertical ? bodyH : bodyW,
      ...(vertical ? { vertical } : {}),
      topPx: effectiveTopPx(set, hfOf('default').headerPx),
      pageHeightPx: twipsToPx(set.pageHeight),
      marginBottomPx: effectiveBottomPx(set, hfOf('default').footerPx),
      ...(hf && hfHasVariant(hf, 'first')
        ? { firstMarginBottomPx: effectiveBottomPx(set, hfOf('first').footerPx) }
        : {}),
      ...(hf && hfHasVariant(hf, 'even')
        ? { evenMarginBottomPx: effectiveBottomPx(set, hfOf('even').footerPx) }
        : {}),
      forceBreak,
      startType: s.startType,
      ...(numberingParity ? { numberingParity } : {}),

      ...(cols > 1
        ? {
            cols,
            ...(sectionColGeom(s).equalWidth ? {} : { colWidths: sectionColGeom(s).widths }),
          }
        : {}),
      ...(colBreakStart && !forceBreak ? { colBreakStart: true } : {}),
    }
  })
}

export function liveSections(
  sections: SectionInfo[],
  blocks: BlockBox[],

  extraPresent?: Set<number>,

  trackedDeleted?: Set<number>,
): SectionInfo[] {
  if (sections.length <= 1) return sections
  const present = new Set<number>(extraPresent)
  for (const b of blocks) if (b.docxIndex !== undefined) present.add(b.docxIndex)
  if (trackedDeleted) for (const i of trackedDeleted) present.delete(i)
  const out: SectionInfo[] = []
  let carryFirst: number | null = null
  let changed = false
  sections.forEach((s, i) => {
    const first = carryFirst ?? s.firstBlockIndex
    carryFirst = null
    if (i < sections.length - 1 && !present.has(s.lastBlockIndex)) {
      changed = true
      carryFirst = first
      return
    }
    out.push(first === s.firstBlockIndex ? s : { ...s, firstBlockIndex: first })
  })
  return changed ? out : sections
}

export function sameSectionInfos(a: readonly SectionInfo[], b: readonly SectionInfo[]): boolean {
  if (a === b) return true
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) {
    const x = a[i]!
    const y = b[i]!
    if (x === y) continue
    const keys = Object.keys(x) as Array<keyof SectionInfo>
    if (keys.length !== Object.keys(y).length) return false
    for (const k of keys) if (x[k] !== y[k]) return false
  }
  return true
}

export function assignSections(blocks: BlockBox[], sections: SectionInfo[]): void {
  const ends = sections.map((s) => s.lastBlockIndex)
  let prev = 0
  for (const block of blocks) {
    let s = prev
    if (block.docxIndex !== undefined) {
      const i = ends.findIndex((end) => block.docxIndex! <= end)
      s = i >= 0 ? i : ends.length - 1
    }
    block.section = s
    prev = s
  }
  foldSectionStartSpaceBefore(blocks, sectionGeoms(sections))
}

export function foldSectionStartSpaceBefore(blocks: BlockBox[], geoms: SectionGeom[]): void {
  for (let i = 1; i < blocks.length; i++) {
    const block = blocks[i]
    const prev = blocks[i - 1]
    const sec = block.section ?? 0
    if (!block.el || sec === (prev.section ?? sec) || !geoms[sec]?.forceBreak) continue
    const after = prev.spaceAfterPx ?? 0
    const margin = block.marginBeforePx ?? (parseFloat(getComputedStyle(block.el).marginTop) || 0)
    const sb = Math.min(margin, after)
    if (sb <= 0.5) continue
    prev.spaceAfterPx = after - sb
    prev.height -= sb
    block.top -= sb
    block.height += sb
    block.spaceBeforePx = (block.spaceBeforePx ?? 0) + sb
    block.leadFoldPx = (block.leadFoldPx ?? 0) + sb
  }
}
