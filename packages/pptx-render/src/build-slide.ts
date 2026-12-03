import type {
  Slide,
  SlideDeck,
  SlideElement,
  TextElement,
  PictureElement,
  GroupElement,
  TableElement,
  ChartElement,
  PassthroughElement,
  ArrowEnd,
} from '@neuprose/pptx-engine'

import { tableRowGridCols } from '@neuprose/pptx-engine/table-grid'
import { elementDurableId, groupChildDurableId } from '@neuprose/pptx-engine/identity'
import { isBackgroundLikeElement } from '@neuprose/pptx-engine/background-promote'
import { buildChartNode } from './build-chart'
import type {
  RenderSlide,
  RenderNode,
  ShapeRenderNode,
  PictureRenderNode,
  GroupRenderNode,
  TableRenderNode,
  TableCellRender,
  ChipRenderNode,
  ArrowEndRender,
} from './render-tree'
import {
  makeViewport,
  placeTransform,
  emuToPx,
  type Viewport,
  type PlacedBox,
  type ParentPlacement,
} from './coords'
import {
  resolveFill,
  resolveStroke,
  resolveShadow,
  resolveGlow,
  resolveReflection,
  type MediaResolver,
} from './fill'
import { layoutText, type TextLayoutInput } from './text-layout'
import { HeuristicMetrics, type FontMetricsProvider } from './metrics'
import { bevelFaceColor, buildCellBevel } from './cell-bevel'
import {
  isConnectorPreset,
  isPillPreset,
  connectorPoints,
  connectorBezier,
  presetPolygon,
  presetPath,
} from './preset-geometry'
import {
  bevelMaterialFaceColor,
  buildBevelFaces,
  buildExtrusion,
  inPlaneRotationDeg,
  flatCameraMirror,
  flattenSvgPath,
  ellipseRing,
  roundRectRing,
} from './scene3d'

export interface BuildOptions {

  fitWidthPx: number

  metrics?: FontMetricsProvider

  media?: MediaResolver

  slideNo?: number

  defaultEaLang?: DefaultEaLang
}

type DefaultEaLang = TextLayoutInput['defaultEaLang']

function withSlideNum(el: SlideElement, num: number): SlideElement {
  if (el.type === 'group') {
    const g = el as GroupElement
    const children = g.children.map((c) => withSlideNum(c, num))
    return children.some((c, i) => c !== g.children[i]) ? { ...g, children } : el
  }
  const text = (el as TextElement).text
  const hit = text?.paragraphs.some((p) =>
    p.runs.some((r) => r.field === 'slidenum' && r.text !== String(num)),
  )
  if (!hit) return el
  return {
    ...el,
    text: {
      ...text!,
      paragraphs: text!.paragraphs.map((p) => ({
        ...p,
        runs: p.runs.map((r) => (r.field === 'slidenum' ? { ...r, text: String(num) } : r)),
      })),
    },
  } as SlideElement
}

const CHIP_LABEL: Record<string, string> = {
  chart: 'Chart',
  table: 'Table',
  smartart: 'SmartArt',
  ole: 'Embedded object',
  connector: 'Connector',
  media: 'Media',
  unknown: 'Unsupported element',
}

function metafileDcColor(
  isMetafile: boolean,
  cc: { from: string; to: string } | undefined,
): { bgColor: string } | undefined {
  if (!isMetafile) return undefined
  if (!cc || !cc.from.toUpperCase().startsWith('#FFFFFF')) return { bgColor: '#FFFFFF' }
  const alpha = cc.to.length >= 9 ? parseInt(cc.to.slice(7, 9), 16) : 255

  return alpha > 0 ? { bgColor: cc.to } : undefined
}

export function buildRenderSlide(
  slide: Slide,
  size: SlideDeck['size'],
  opts: BuildOptions,
): RenderSlide {
  const vp = makeViewport(size, opts.fitWidthPx)
  const metrics = opts.metrics ?? new HeuristicMetrics()
  const subNum =
    opts.slideNo != null
      ? (el: SlideElement) => withSlideNum(el, opts.slideNo!)
      : (el: SlideElement) => el

  const subBg = (e: SlideElement): SlideElement => {
    if (e.type === 'group') {
      const g = e as GroupElement
      const children = g.children.map(subBg)
      return children.some((c, i) => c !== g.children[i]) ? { ...g, children } : e
    }
    return (e.type === 'shape' || e.type === 'text') &&
      (e as TextElement).useBgFill &&
      slide.background
      ? ({ ...e, fill: slide.background } as SlideElement)
      : e
  }
  const sub = (el: SlideElement): SlideElement => subBg(subNum(el))
  const nodes: RenderNode[] = []

  for (const el of slide.decorations ?? []) {
    const node = buildNode(sub(el), vp, metrics, opts.media, opts.defaultEaLang, { x: 0, y: 0 })
    if (node && node.type !== 'placeholder-chip') {
      node.decoration = true
      nodes.push(node)
    }
  }

  let bgLeading = 0
  while (
    bgLeading < slide.elements.length &&
    isBackgroundLikeElement(slide.elements[bgLeading]!, size)
  ) {
    bgLeading += 1
  }
  for (const [i, el] of slide.elements.entries()) {
    const node = buildNode(sub(el), vp, metrics, opts.media, opts.defaultEaLang, { x: 0, y: 0 })
    if (node) {
      if (i < bgLeading) node.background = true
      nodes.push(node)
    }

    for (const us of el.type === 'chart' ? ((el as ChartElement).userShapes ?? []) : []) {
      const n = buildNode(us, vp, metrics, opts.media, opts.defaultEaLang, { x: 0, y: 0 })
      if (n && n.type !== 'placeholder-chip') {
        n.decoration = true
        nodes.push(n)
      }
    }
  }

  const sldOpen = /<p:sld\b[^>]*>/.exec(slide.bodyPrefix)?.[0]
  const hidden = !!sldOpen && /\sshow="0"/.test(sldOpen)
  return {
    widthPx: vp.widthPx,
    heightPx: vp.heightPx,
    scale: vp.scale,
    background: resolveFill(slide.background, vp, opts.media),
    ...(slide.bgOwn ? { bgOwn: true } : {}),
    ...(slide.masterSpHidden ? { bgGraphicsHidden: true } : {}),
    nodes,
    ...(hidden ? { hidden: true } : {}),
    partPath: slide.path,
  }
}

function buildNode(
  el: SlideElement,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
  parentOffset: ParentPlacement,
  parentGroup?: SlideElement,
): RenderNode | null {
  const node = buildNodeInner(el, vp, metrics, media, defaultEaLang, parentOffset)

  if (node) {
    if (el.redact) node.redact = el.redact
    const durable = parentGroup ? groupChildDurableId(parentGroup, el) : elementDurableId(el)
    if (durable) node.durableId = durable
  }
  return node
}

function buildNodeInner(
  el: SlideElement,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
  parentOffset: ParentPlacement,
): RenderNode | null {
  const box = placeTransform(el.transform, vp, parentOffset)
  switch (el.type) {
    case 'text':
    case 'shape':
      return buildShape(el as TextElement, box, vp, metrics, media, defaultEaLang)
    case 'picture':
      return buildPicture(el as PictureElement, box, vp, media)
    case 'group':
      return buildGroup(el as GroupElement, box, vp, metrics, media, defaultEaLang)
    case 'table':
      return buildTable(el as TableElement, box, vp, metrics, media, defaultEaLang)
    case 'chart': {
      const chartEl = el as ChartElement
      const appCreated = chartEl.descr === 'aislides-chart'

      const node =
        buildChartNode(`r_${el.id}`, el.id, chartEl.chart, box, vp, metrics, media) ??
        chipNode(el.id, box, 'chart', CHIP_LABEL['chart']!)
      if (appCreated && node.type === 'chart') {
        ;(node as import('./render-tree').ChartRenderNode).appCreated = true
      }
      if (node.type === 'chart') {
        ;(node as import('./render-tree').ChartRenderNode).styleInfo = chartStyleInfo(chartEl.chart)
        if (chartEl.chart.bgFill) {
          const bg = resolveFill(chartEl.chart.bgFill, vp, media)
          if (bg.kind !== 'none') (node as import('./render-tree').ChartRenderNode).bgFill = bg
        }
        if (chartEl.chart.border) {
          ;(node as import('./render-tree').ChartRenderNode).border = {
            color: chartEl.chart.border.color,
            widthPx: emuToPx(chartEl.chart.border.widthEmu, vp.scale),
          }
        }
        const plotRect = (node as import('./render-tree').ChartRenderNode).plotRect
        if (plotRect && chartEl.chart.plotFill) {
          const f = resolveFill(chartEl.chart.plotFill, vp, media)
          if (f.kind !== 'none') plotRect.fill = f
        }

        for (const ul of chartEl.chart.userLines ?? []) {
          ;(node as import('./render-tree').ChartRenderNode).axisLines.push({
            x1: ul.x1 * box.w,
            y1: ul.y1 * box.h,
            x2: ul.x2 * box.w,
            y2: ul.y2 * box.h,
            color: ul.color,
            widthPx: Math.max(emuToPx(ul.widthEmu, vp.scale), 0.75),
          })
        }
      }
      return node
    }
    case 'passthrough': {
      const pt = el as PassthroughElement

      if (pt.previewShapes?.length) {

        const fx = pt.transform.offset.cx
        const fy = pt.transform.offset.cy
        let bx = 0
        let by = 0
        for (const sh of pt.previewShapes) {
          const o = sh.transform?.offset
          if (!o) continue

          const th = (((sh.transform?.rot ?? 0) / 60000) * Math.PI) / 180
          const hw = Math.abs((o.cx / 2) * Math.cos(th)) + Math.abs((o.cy / 2) * Math.sin(th))
          const hh = Math.abs((o.cx / 2) * Math.sin(th)) + Math.abs((o.cy / 2) * Math.cos(th))
          bx = Math.max(bx, o.x + o.cx / 2 + hw)
          by = Math.max(by, o.y + o.cy / 2 + hh)
        }
        const pseudo: GroupElement = {
          id: pt.id,
          type: 'group',
          anchor: pt.anchor,
          transform: pt.transform,
          children: pt.previewShapes,

          childOffset: {
            x: 0,
            y: 0,
            cx: bx > fx * 1.2 ? bx : fx,
            cy: by > fy * 1.2 ? by : fy,
          },
        }
        const group = buildGroup(pseudo, box, vp, metrics, media, defaultEaLang)
        if (pt.kind === 'smartart') group.selectionSourceKind = 'smartart'
        return group
      }

      if (pt.previewPicture) {
        const pic = buildPicture({ ...pt.previewPicture, id: pt.id }, box, vp, media)
        if (pic?.type === 'picture') {
          pic.ole = true
          if (!pic.fill) pic.bgColor = '#FFFFFF'
        }
        return pic
      }
      if (pt.noChip) return null
      return buildChip(pt, box)
    }
    default:
      return null
  }
}

function resolveArrowEnd(end: ArrowEnd, strokeWidthEmu: number, scale: number): ArrowEndRender {
  const lw = Math.max(emuToPx(strokeWidthEmu, scale), 1)
  const sizeMultW = end.w === 'sm' ? 2 : end.w === 'lg' ? 5 : 3
  const sizeMultL = end.len === 'sm' ? 2 : end.len === 'lg' ? 5 : 3
  return {
    type: end.type as ArrowEndRender['type'],
    widthPx: Math.max(lw * sizeMultW, 4),
    lengthPx: Math.max(lw * sizeMultL, 4),
  }
}

function scaleUnitPath(d: string, w: number, h: number): string {
  let i = 0
  return d
    .split(' ')
    .map((tok) => {
      const n = Number(tok)
      if (!Number.isFinite(n)) return tok
      return String(Math.round(n * (i++ % 2 === 0 ? w : h) * 100) / 100)
    })
    .join(' ')
}

function buildShape(
  el: TextElement,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
): ShapeRenderNode {
  const node: ShapeRenderNode = {
    id: `r_${el.id}`,
    type: el.type,
    box,
    sourceId: el.id,
    fill: resolveFill(el.fill, vp, media),
    ...(el.fillOverlay ? { fillOverlay: resolveFill(el.fillOverlay, vp, media) } : {}),
    ...(el.placeholder ? { placeholder: el.placeholder } : {}),
    ...(el.txBox ? { txBox: true } : {}),
    ...(el.presetGeometry ? { presetGeometry: el.presetGeometry } : {}),
    ...(el.softEdge ? { softEdgePx: emuToPx(el.softEdge, vp.scale) } : {}),
  }

  if (el.adjust) node.adjust = { ...el.adjust }

  if (el.customGeometry) {
    const g = el.customGeometry
    if (g.path) node.pathData = scaleUnitPath(g.path, box.w, box.h)
    if (g.fillPath) node.fillPathData = scaleUnitPath(g.fillPath, box.w, box.h)
    if (g.strokePath) node.strokePathData = scaleUnitPath(g.strokePath, box.w, box.h)
  } else if (el.presetGeometry === 'roundRect') {

    const adj = el.adjust?.adj ?? 16667
    node.cornerRadiusPx = (Math.min(box.w, box.h) * Math.min(Math.max(adj, 0), 50000)) / 100000
  } else if (isPillPreset(el.presetGeometry)) {
    node.cornerRadiusPx = Math.min(box.w, box.h) / 2
  } else if (isConnectorPreset(el.presetGeometry)) {

    const pts = connectorPoints(el.presetGeometry!, box.w, box.h, box.flipH, box.flipV, el.adjust)
    const isCurved = /^curvedConnector/.test(el.presetGeometry ?? '')
    const bezier = isCurved ? connectorBezier(pts) : undefined
    const strokeWidth = el.stroke?.width ?? 12700
    node.line = {
      points: pts,
      ...(bezier?.length ? { bezier } : {}),
      ...(el.stroke?.headEnd
        ? { headEnd: resolveArrowEnd(el.stroke.headEnd, strokeWidth, vp.scale) }
        : {}),
      ...(el.stroke?.tailEnd
        ? { tailEnd: resolveArrowEnd(el.stroke.tailEnd, strokeWidth, vp.scale) }
        : {}),
    }
    node.box = { ...box, flipH: false, flipV: false }
  } else if (el.presetGeometry && el.presetGeometry !== 'rect') {
    const poly = presetPolygon(el.presetGeometry, box.w, box.h, el.adjust)
    if (poly) node.polygonPoints = poly
    else {
      const p = presetPath(el.presetGeometry, box.w, box.h, el.adjust)
      if (p) {
        if (p.path) node.pathData = p.path
        if (p.fillPath) node.fillPathData = p.fillPath
        if (p.strokePath) node.strokePathData = p.strokePath
      }
    }
  }

  if (el.noGeometry) node.fill = { kind: 'none' }
  const stroke = el.noGeometry ? undefined : resolveStroke(el.stroke, vp)
  if (stroke) node.stroke = stroke
  const shadow = resolveShadow(el.shadow, vp)
  if (shadow) node.shadow = shadow
  const glow = resolveGlow(el.glow, vp)
  if (glow) node.glow = glow
  const reflection = resolveReflection(el.reflection, vp)
  if (reflection) node.reflection = reflection
  if (el.scene3d) applyScene3D(el, node, vp)
  if (el.text && el.text.paragraphs.length) {
    node.text = layoutText({
      body: el.text,
      boxWidthPx: box.w,
      boxHeightPx: box.h,
      metrics,
      vp,
      media,
      defaultEaLang,
    })
    if (el.text.paragraphs.some((p) => p.runs.some((r) => r.equation))) {
      let paragraphIndex = -1
      const paragraphRuns: NonNullable<typeof node.text>['lines'][number]['runs'][] = []
      for (const line of node.text.lines) {
        if (line.paraStart || paragraphIndex < 0) paragraphIndex++
        ;(paragraphRuns[paragraphIndex] ??= []).push(...line.runs)
      }
      node.mathParagraphs = el.text.paragraphs.map((p, pi) => ({
        align: p.align ?? 'left',
        runs: p.runs.map((r, ri) => {
          const glyph = paragraphRuns[pi]?.find((g) => g.srcRunIdx === ri)
          return {
            text: r.text,
            equation: r.equation,
            fontSizePx:
              glyph?.fontSizePx ??
              emuToPx((r.fontSize ?? p.defRPr?.fontSize ?? 18) * 12700, vp.scale) *
                (node.text?.fontScale ?? 1),
            color: r.color ?? glyph?.color ?? '#000000',
            fontFamily: r.fontFamily ?? glyph?.fontFamily ?? 'Cambria Math',
            bold: r.bold,
            italic: r.italic,
          }
        }),
      }))
    }
  }
  return node
}

function applyScene3D(el: TextElement, node: ShapeRenderNode, vp: Viewport): void {
  if (node.line) return
  const scene = el.scene3d!
  const spin = inPlaneRotationDeg(scene)
  const depthPx = emuToPx(scene.extrusionEmu ?? 0, vp.scale)
  const box = node.box
  let rings: number[][] | undefined
  if (node.pathData ?? node.fillPathData)
    rings = flattenSvgPath((node.pathData ?? node.fillPathData)!)
  else if (node.polygonPoints) rings = [node.polygonPoints]
  else if (node.presetGeometry === 'ellipse' || node.presetGeometry === 'circle')
    rings = [ellipseRing(box.w, box.h)]
  else if (node.cornerRadiusPx != null) rings = [roundRectRing(box.w, box.h, node.cornerRadiusPx)]
  else rings = [[0, 0, box.w, 0, box.w, box.h, 0, box.h]]
  if (!rings.length) return
  const fill = node.fill
  const frontSolid = fill.kind === 'solid' ? fill.color : undefined
  const gradientMid =
    fill.kind === 'gradient' && fill.stops.length
      ? fill.stops[Math.floor(fill.stops.length / 2)]!.color
      : undefined
  const frontColor = frontSolid ?? gradientMid ?? '#FFFFFF'
  if (spin != null) {
    if (spin !== 0) node.box = { ...node.box, rotationDeg: node.box.rotationDeg + spin }

    if (depthPx <= 0 && fill.kind !== 'none') {
      const bev = scene.bevelTop
        ? buildBevelFaces({
            rings,
            w: box.w,
            h: box.h,
            scene,
            frontColor,
            bevelPx: emuToPx(scene.bevelTop.wEmu, vp.scale),
            ...(node.stroke
              ? { strokeColor: node.stroke.color, strokeWidthPx: node.stroke.widthPx }
              : {}),
            ...(fill.kind !== 'solid' ? { frontUsesFill: true } : {}),
          })
        : null
      if (bev) node.extrusion = bev
      else if (fill.kind === 'solid') {
        const tinted = bevelMaterialFaceColor(fill.color, scene)
        if (tinted !== fill.color) node.fill = { ...fill, color: tinted }
      }
    }
    return
  }

  const sideColor = scene.extrusionColor ?? node.stroke?.color ?? frontColor
  const ext = buildExtrusion({
    rings,
    w: box.w,
    h: box.h,
    depthPx,
    zPx: emuToPx(scene.zEmu ?? 0, vp.scale),
    scene,
    frontColor,
    sideColor,
    ...(node.stroke ? { strokeColor: node.stroke.color, strokeWidthPx: node.stroke.widthPx } : {}),
    ...(fill.kind !== 'solid' ? { frontUsesFill: true } : {}),
  })
  if (ext) node.extrusion = ext
}

function pictureClip(
  preset: string | undefined,
  box: PlacedBox,
  adjust?: Record<string, number>,
): PictureRenderNode['clip'] {
  if (!preset || preset === 'rect') return undefined
  if (preset === 'roundRect') {
    const adj = adjust?.adj ?? 16667
    return { cornerRadiusPx: (Math.min(box.w, box.h) * Math.min(Math.max(adj, 0), 50000)) / 100000 }
  }
  if (isPillPreset(preset)) return { cornerRadiusPx: Math.min(box.w, box.h) / 2 }
  if (preset === 'ellipse') {

    const rx = box.w / 2
    const ry = box.h / 2
    return {
      pathData: `M 0 ${ry} A ${rx} ${ry} 0 1 0 ${box.w} ${ry} A ${rx} ${ry} 0 1 0 0 ${ry} Z`,
    }
  }
  const poly = presetPolygon(preset, box.w, box.h, adjust)
  if (poly) return { polygonPoints: poly }
  const p = presetPath(preset, box.w, box.h, adjust)
  if (p?.path) return { pathData: p.path }
  return undefined
}

function buildPicture(
  el: PictureElement,
  box: PlacedBox,
  vp: Viewport,
  media: MediaResolver | undefined,
): PictureRenderNode {
  const dataUrl = el.dataUrl ?? (el.mediaRef ? media?.(el.mediaRef) : undefined)

  const geomPath = el.customGeometry
    ? (el.customGeometry.path ?? el.customGeometry.fillPath)
    : undefined
  const clip = geomPath
    ? { pathData: scaleUnitPath(geomPath, box.w, box.h) }
    : pictureClip(el.presetGeometry, box, el.adjust)

  if (el.scene3d) {
    const m = flatCameraMirror(el.scene3d)
    if (m)
      box = {
        ...box,
        flipH: box.flipH !== m.flipH,
        flipV: box.flipV !== m.flipV,
        rotationDeg: box.rotationDeg + m.rotationDeg,
      }
  }

  const isMetafile =
    typeof dataUrl === 'string' &&
    (/^data:image\/(x-)?(emf|wmf|emz|wmz)[;,]/.test(dataUrl) ||
      /^neuprose-slide-media:.*[?&]mime=image%2F(?:x-)?(emf|wmf)(?:&|$)/i.test(dataUrl))
  const node: PictureRenderNode = {
    id: `r_${el.id}`,
    type: 'picture',
    box,
    sourceId: el.id,
    ...(dataUrl ? { dataUrl } : {}),
    ...(clip ? { clip } : {}),
    ...(el.srcRect ? { srcRect: el.srcRect } : {}),
    ...(el.opacity != null ? { opacity: el.opacity } : {}),
    ...(el.softEdge ? { softEdgePx: emuToPx(el.softEdge, vp.scale) } : {}),
    ...(el.media ? { media: el.media.kind } : {}),
    ...(el.model3d ? { model3d: { ...el.model3d.rot } } : {}),
    ...(el.redact ? { redact: el.redact } : {}),
    ...(el.name ? { name: el.name } : {}),
    ...(el.descr ? { descr: el.descr } : {}),
    ...(el.fill && el.fill.type !== 'none' ? { fill: resolveFill(el.fill, vp, media) } : {}),

    ...(el.fill && el.fill.type !== 'none'
      ? {}
      : (metafileDcColor(isMetafile, el.clrChange) ?? {})),
    ...(el.duotone ? { duotone: el.duotone } : {}),
    ...(el.lum ? { lum: el.lum } : {}),
    ...(el.clrChange ? { clrChange: el.clrChange } : {}),
    ...(el.biLevel != null ? { biLevel: el.biLevel } : {}),
  }
  const stroke = resolveStroke(el.stroke, vp)
  if (stroke) node.stroke = stroke
  const shadow = resolveShadow(el.shadow, vp)
  if (shadow) node.shadow = shadow
  const glow = resolveGlow(el.glow, vp)
  if (glow) node.glow = glow
  const reflection = resolveReflection(el.reflection, vp)
  if (reflection) node.reflection = reflection
  return node
}

function buildGroup(
  el: GroupElement,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
): GroupRenderNode {

  const ch = el.childOffset
  const chX = ch?.x ?? el.transform.offset.x
  const chY = ch?.y ?? el.transform.offset.y
  const chCx = ch?.cx || el.transform.offset.cx
  const chCy = ch?.cy || el.transform.offset.cy
  const chWpx = emuToPx(chCx, vp.scale)
  const chHpx = emuToPx(chCy, vp.scale)
  const childScaleX = chWpx > 0 ? box.w / chWpx : 1
  const childScaleY = chHpx > 0 ? box.h / chHpx : 1
  const parentOffset: ParentPlacement = {
    x: -emuToPx(chX, vp.scale) * childScaleX,
    y: -emuToPx(chY, vp.scale) * childScaleY,
    scaleX: childScaleX,
    scaleY: childScaleY,
  }

  const children: RenderNode[] = []
  for (const child of el.children ?? []) {
    const c = buildNode(child, vp, metrics, media, defaultEaLang, parentOffset, el)
    if (c) children.push(c)
  }
  return {
    id: `r_${el.id}`,
    type: 'group',
    box,
    sourceId: el.id,
    children,
    ...(Math.abs(childScaleX - 1) > 1e-6 ? { childScaleX } : {}),
    ...(Math.abs(childScaleY - 1) > 1e-6 ? { childScaleY } : {}),
  }
}

function buildTable(
  el: TableElement,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
): TableRenderNode {

  const extWpx = emuToPx(el.transform?.offset.cx ?? 0, vp.scale)
  const extHpx = emuToPx(el.transform?.offset.cy ?? 0, vp.scale)
  const groupScaleX = extWpx > 0 ? box.w / extWpx : 1
  const groupScaleY = extHpx > 0 ? box.h / extHpx : 1
  const colPx = el.colWidths.map((w) => emuToPx(w, vp.scale) * groupScaleX)

  const rowPx = el.rowHeights.map((h) => emuToPx(h, vp.scale) * groupScaleY)

  const colX: number[] = [0]
  for (const w of colPx) colX.push(colX[colX.length - 1]! + w)
  const totalW = colX[colX.length - 1]!
  if (Math.abs(totalW - box.w) > 0.5) box = { ...box, w: totalW }

  el.rows.forEach((row, r) => {
    const gridCols = tableRowGridCols(row)
    row.forEach((cell, tcIdx) => {
      const cIdx = gridCols[tcIdx]!
      if (cell.merged || (cell.rowSpan ?? 1) > 1) return
      if (!cell.text || !cell.text.paragraphs.length) return
      const x = colX[cIdx] ?? 0
      const w = (colX[Math.min(cIdx + (cell.gridSpan ?? 1), colX.length - 1)] ?? x) - x
      const probe = layoutText({
        body: cell.text,
        boxWidthPx: w,
        boxHeightPx: rowPx[r] ?? 0,
        metrics,
        vp,
        media,
        defaultEaLang,
        trimEdgeSpacing: true,
      })

      const needed = (probe.inkBottom ?? probe.contentHeight) + probe.insets.t + probe.insets.b
      if (needed > (rowPx[r] ?? 0)) rowPx[r] = needed
    })
  })
  el.rows.forEach((row, r) => {
    const gridCols = tableRowGridCols(row)
    row.forEach((cell, tcIdx) => {
      const cIdx = gridCols[tcIdx]!
      const span = cell.rowSpan ?? 1
      if (cell.merged || span <= 1) return
      if (!cell.text || !cell.text.paragraphs.length) return
      const x = colX[cIdx] ?? 0
      const w = (colX[Math.min(cIdx + (cell.gridSpan ?? 1), colX.length - 1)] ?? x) - x
      const count = Math.min(span, rowPx.length - r)
      if (count <= 0) return
      let cur = 0
      for (let i = 0; i < count; i++) cur += rowPx[r + i] ?? 0
      const probe = layoutText({
        body: cell.text,
        boxWidthPx: w,
        boxHeightPx: cur,
        metrics,
        vp,
        media,
        defaultEaLang,
        trimEdgeSpacing: true,
      })
      const needed = (probe.inkBottom ?? probe.contentHeight) + probe.insets.t + probe.insets.b
      if (needed > cur) {
        const extra = (needed - cur) / count
        for (let i = 0; i < count; i++) rowPx[r + i] = (rowPx[r + i] ?? 0) + extra
      }
    })
  })

  const rowY: number[] = [0]
  for (const h of rowPx) rowY.push(rowY[rowY.length - 1]! + h)
  const totalH = rowY[rowY.length - 1]!
  if (totalH > box.h + 0.5) box = { ...box, h: totalH }

  const cells: TableCellRender[] = []
  el.rows.forEach((row, r) => {
    const gridCols = tableRowGridCols(row)
    row.forEach((cell, tcIdx) => {
      const cIdx = gridCols[tcIdx]!
      const gridSpan = cell.gridSpan ?? 1
      if (cell.merged) return
      const rowSpan = cell.rowSpan ?? 1
      const xLogical = colX[cIdx] ?? 0
      const y = rowY[r] ?? 0
      const w = (colX[Math.min(cIdx + gridSpan, colX.length - 1)] ?? xLogical) - xLogical
      const h = (rowY[Math.min(r + rowSpan, rowY.length - 1)] ?? y) - y

      const x = el.rtl ? totalW - xLogical - w : xLogical
      const out: TableCellRender = {
        x,
        y,
        w,
        h,
        row: r,
        col: tcIdx,
        ...(gridSpan > 1 ? { gridSpan } : {}),
        ...(rowSpan > 1 ? { rowSpan } : {}),

        fill: resolveFill(cell.fill, vp, media, { x: -x, y: -y, w: totalW, h: totalH }),
      }

      if (cell.bevel && out.fill.kind === 'solid') {
        const bw = Math.min(emuToPx(cell.bevel.widthEmu, vp.scale), w / 2, h / 2)
        if (bw >= 0.5) {
          out.bevel = buildCellBevel(out.fill.color, bw, cell.bevel.preset, cell.bevel.lightDir)
          out.fill = { kind: 'solid', color: bevelFaceColor(out.fill.color) }
        }
      }
      const borders: NonNullable<TableCellRender['borders']> = {}
      for (const k of ['l', 'r', 't', 'b'] as const) {
        const s = resolveStroke(cell.borders?.[k], vp)

        if (s) borders[el.rtl && k === 'l' ? 'r' : el.rtl && k === 'r' ? 'l' : k] = s
      }
      if (Object.keys(borders).length) out.borders = borders
      if (cell.text && cell.text.paragraphs.length) {
        out.text = layoutText({
          body: cell.text,
          boxWidthPx: w,
          boxHeightPx: h,
          metrics,
          vp,
          media,
          defaultEaLang,
          trimEdgeSpacing: true,
        })
      }
      cells.push(out)
    })
  })

  return {
    id: `r_${el.id}`,
    type: 'table',
    box,
    sourceId: el.id,
    cells,
    ...(el.bgFill ? { bgFill: resolveFill(el.bgFill, vp, media) } : {}),
    gridX: colX,
    gridY: rowY,
    ...(el.rtl ? { rtl: true } : {}),
    ...(el.styleFlags ? { styleFlags: el.styleFlags } : {}),
  }
}

function chartStyleInfo(m: ChartElement['chart']): import('./render-tree').ChartStyleInfo {
  const kind =
    m.kind === 'bar'
      ? m.series.some((s) => s.plotKind === 'line')
        ? 'comboBarLine'
        : m.grouping === 'stacked' || m.grouping === 'percentStacked'
          ? 'barStacked'
          : m.pseudo3D
            ? 'bar3D'
            : 'bar'
      : m.kind === 'pie'
        ? (m.holePct ?? 0) > 0
          ? 'doughnut'
          : m.pseudo3D
            ? 'pie3D'
            : 'pie'
        : m.kind === 'funnel' || m.kind === 'sunburst'
          ? 'unknown'
          : m.kind
  return {
    kind,
    legendPos: m.legendPos == null ? 'none' : m.legendPos === 'tr' ? 'r' : m.legendPos,
    dataLabels: !!m.dataLabels,
    gridlines: !!m.valAxis?.gridColor,
    ...(m.title ? { title: m.title } : {}),
    ...(m.catAxis?.title ? { catAxisTitle: m.catAxis.title } : {}),
    ...(m.valAxis?.title ? { valAxisTitle: m.valAxis.title } : {}),
    ...(m.gapWidthPct != null ? { gapWidthPct: m.gapWidthPct } : {}),
  }
}

function buildChip(el: PassthroughElement, box: PlacedBox): ChipRenderNode {
  return chipNode(el.id, box, el.kind, CHIP_LABEL[el.kind] ?? el.kind)
}

function chipNode(sourceId: string, box: PlacedBox, kind: string, label: string): ChipRenderNode {
  return {
    id: `r_${sourceId}`,
    type: 'placeholder-chip',
    box,
    sourceId,
    kind,
    label,
  }
}
