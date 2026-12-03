import { contrastRatio } from '@neuprose/pipelines/slides'
import type { PlacedBox, RenderNode, RenderSlide, ShapeRenderNode } from '@neuprose/pptx-render'
import type { NativeVisualFinding } from './native-visual-review'

const MIN_OBVIOUS_CONTRAST = 3

function opaqueHex(color: string): string | undefined {
  const match = /^#?([\da-f]{6})(?:([\da-f]{2}))?$/i.exec(color)
  return match && (!match[2] || match[2].toLowerCase() === 'ff')
    ? `#${match[1]!.toUpperCase()}`
    : undefined
}

function plainBox(box: PlacedBox): boolean {
  return [box.x, box.y, box.w, box.h, box.rotationDeg].every(Number.isFinite) &&
    box.w > 0 && box.h > 0 && box.rotationDeg === 0 && !box.flipH && !box.flipV
}

function intersects(a: PlacedBox, b: PlacedBox): boolean {
  return a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h
}

function contains(outer: PlacedBox, inner: PlacedBox): boolean {
  return outer.x <= inner.x && outer.y <= inner.y &&
    outer.x + outer.w >= inner.x + inner.w && outer.y + outer.h >= inner.y + inner.h
}

function rectangular(node: ShapeRenderNode): boolean {
  return (!node.presetGeometry || node.presetGeometry === 'rect') &&
    !node.cornerRadiusPx && !node.polygonPoints && !node.pathData &&
    !node.fillPathData && !node.strokePathData && !node.line
}

function hasEffects(node: ShapeRenderNode): boolean {
  return !!(node.fillOverlay || node.softEdgePx || node.shadow || node.glow ||
    node.reflection || node.extrusion || node.stroke || node.mathParagraphs)
}

function simpleText(node: ShapeRenderNode): boolean {
  const text = node.text
  if (!text) return true
  if (text.vert || text.txWarp || text.extrusion) return false
  const bounds: { x: number; y: number; w: number; h: number }[] = []
  for (const line of text.lines) {
    for (const run of line.runs) {
      if (!run.text.trim() && !run.image) continue
      if (run.image || run.italic || run.rotate90 || run.rotate270 || run.highlight || run.gradient ||
          run.outline || run.shadow || run.glow || run.reflection ||
          ![run.x, run.baselineY, run.widthPx, run.fontSizePx, line.top, line.height,
            text.insets.l, text.insets.t].every(Number.isFinite) ||
          run.widthPx <= 0 || run.fontSizePx <= 0 || line.height <= 0) return false

      const x = text.insets.l + run.x
      const top = text.insets.t + run.baselineY - run.fontSizePx
      const bottom = text.insets.t + run.baselineY + run.fontSizePx / 2
      const horizontalSlack = run.fontSizePx / 8
      if (x < horizontalSlack || x + run.widthPx + horizontalSlack > node.box.w ||
          top < 0 || bottom > node.box.h) return false
      const rect = { x, y: text.insets.t + line.top, w: run.widthPx, h: line.height }
      if (bounds.some((other) => rect.x < other.x + other.w && other.x < rect.x + rect.w &&
          rect.y < other.y + other.h && other.y < rect.y + rect.h)) return false
      bounds.push(rect)
    }
  }
  return true
}

function boundedNode(node: RenderNode): boolean {
  if (!plainBox(node.box)) return false
  if (node.type === 'shape' || node.type === 'text')
    return !hasEffects(node) && !node.line && simpleText(node)
  if (node.type === 'picture')
    return !node.shadow && !node.glow && !node.reflection && !node.stroke && !node.softEdgePx

  return node.type === 'placeholder-chip'
}

function simpleSolidFill(node: ShapeRenderNode): string | undefined {
  return rectangular(node) && !hasEffects(node) && node.fill.kind === 'solid'
    ? opaqueHex(node.fill.color)
    : undefined
}

function backgroundAt(slide: RenderSlide, index: number, node: ShapeRenderNode): string | undefined {
  const ownFill = simpleSolidFill(node)
  if (ownFill) return ownFill
  if (node.fill.kind !== 'none') return undefined

  for (let i = index - 1; i >= 0; i--) {
    const behind = slide.nodes[i]!
    if (!boundedNode(behind)) return undefined
    if (!intersects(behind.box, node.box)) continue
    if (behind.type !== 'shape' && behind.type !== 'text') return undefined
    const hasText = behind.text?.lines.some((line) => line.runs.some((run) => run.text.trim() || run.image))
    if (behind.fill.kind === 'none' && !hasText && !behind.line) continue
    if (!hasText && contains(behind.box, node.box)) return simpleSolidFill(behind)
    return undefined
  }
  return slide.background.kind === 'solid' ? opaqueHex(slide.background.color) : undefined
}

export function findNativeSampleContrastIssues(slide: RenderSlide): NativeVisualFinding[] {
  const issues: NativeVisualFinding[] = []
  if (![slide.widthPx, slide.heightPx].every(Number.isFinite) || slide.widthPx <= 0 || slide.heightPx <= 0)
    return issues
  for (let index = 0; index < slide.nodes.length; index++) {
    const node = slide.nodes[index]!
    if ((node.type !== 'shape' && node.type !== 'text') || node.decoration || !node.text ||
        !plainBox(node.box) || !rectangular(node) || hasEffects(node) || !simpleText(node) ||
        node.box.x < 0 || node.box.y < 0 || node.box.x + node.box.w > slide.widthPx ||
        node.box.y + node.box.h > slide.heightPx) continue

    if (slide.nodes.slice(index + 1).some((above) => !boundedNode(above) || intersects(above.box, node.box)))
      continue
    const background = backgroundAt(slide, index, node)
    if (!background) continue
    const runs = node.text.lines.flatMap((line) => line.runs).filter((run) => run.text.trim())
    const colors = runs.map((run) => opaqueHex(run.color))
    if (colors.some((color) => !color)) continue
    const worst = colors.reduce<{ color: string; ratio: number } | undefined>((result, color) => {
      const ratio = contrastRatio(color!, background)
      return !result || ratio < result.ratio ? { color: color!, ratio } : result
    }, undefined)
    if (!worst || worst.ratio >= MIN_OBVIOUS_CONTRAST) continue
    const id = node.durableId ?? node.sourceId
    issues.push({
      severity: 'major',
      category: 'contrast',
      location: `Editable text object ${id}`,
      problem: `Text color ${worst.color} on the verified solid background ${background} has only ${worst.ratio.toFixed(2)}:1 contrast and is difficult to read.`,
      suggestion: 'Change the editable text color or its solid background to achieve clearly readable contrast, then render and review the sample again.',
      elementIds: [id],
    })
  }
  return issues
}

export function findNativeSampleGeometryIssues(slide: RenderSlide): NativeVisualFinding[] {
  const issues: NativeVisualFinding[] = []
  if (![slide.widthPx, slide.heightPx].every(Number.isFinite) || !(slide.widthPx > 0 && slide.heightPx > 0))
    return issues
  const canvasArea = slide.widthPx * slide.heightPx
  for (const node of slide.nodes) {
    if ((node.type !== 'shape' && node.type !== 'text') || node.decoration ||
        !/^(?:trapezoid|parallelogram|flowChartInputOutput|flowChartManualOperation)$/i.test(node.presetGeometry ?? ''))
      continue
    const hasBody = node.text?.lines.some((line) => line.runs.some((run) => !run.isBullet && (run.text.trim() || run.image))) ||
      node.mathParagraphs?.some((paragraph) => paragraph.runs.some((run) => run.text.trim() || run.equation))
    if (hasBody || !(node.box.w > slide.widthPx * 0.2 || (node.box.w * node.box.h) / canvasArea > 0.06)) continue
    const id = node.durableId ?? node.sourceId ?? node.id
    issues.push({
      severity: 'major',
      category: 'composition',
      location: `Editable shape ${id}`,
      problem: 'An oversized trapezoid or parallelogram has no body content and reads as an empty focal placeholder.',
      suggestion: 'Replace it with a layered stack of rounded cards, a node matrix, metric capsules and connector lines, then render and review the sample again.',
      elementIds: [id],
    })
  }
  return issues
}
