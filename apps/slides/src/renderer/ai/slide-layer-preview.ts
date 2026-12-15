import type { RenderNode, RenderSlide } from '@neuprose/pptx-render'

// Each plane owns one transparent Konva stage. Never allocate a stage per object.
const MAX_PLANES = 5

export function canSelectLayerNode(node: RenderNode): boolean {
  return !!node.sourceId && !node.decoration && !node.background && node.type !== 'placeholder-chip'
}

function kind(node: RenderNode) {
  if (node.type === 'shape' || node.type === 'text') {
    if (
      node.text?.lines.some((line) => line.runs.some((run) => run.text.trim())) ||
      node.mathParagraphs?.length
    )
      return 'text'
    if (node.fill?.kind === 'image') return 'picture'
  }
  return node.type
}

// A single group or table can be much more expensive than the top-level count suggests.
function tooLarge(slide: RenderSlide): boolean {
  const { widthPx, heightPx } = slide
  if (!(widthPx >= 1 && heightPx >= 1 && widthPx * heightPx <= 16_000_000)) return true
  let remaining = 600
  function exceedsBudget(node: RenderNode): boolean {
    if (--remaining < 0) return true
    if (node.type === 'group') return node.children.some(exceedsBudget)
    if (node.type === 'table') remaining -= node.cells.length
    if (node.type === 'chart') {
      remaining -=
        node.labels.length +
        node.bars.length +
        node.markers.length +
        node.polylines.length +
        (node.paths?.length ?? 0) +
        (node.wedges?.length ?? 0)
    }
    if ((node.type === 'shape' || node.type === 'text') && node.text) {
      for (const line of node.text.lines) {
        remaining -= Math.max(1, line.runs.length) / 4
        if (remaining < 0) return true
      }
    }
    return remaining < 0
  }
  return slide.nodes.some(exceedsBudget)
}

export function planSlideLayers(slide: RenderSlide) {
  const { nodes, background } = slide
  const selectable = nodes.filter(canSelectLayerNode)
  const imageBase = background.kind === 'image'
  const limited = tooLarge(slide)
  const only = nodes.length === 1 ? nodes[0] : undefined
  const singleImage = imageBase
    ? !nodes.length
    : !!only &&
      (only.type === 'picture'
        ? !only.media && !only.model3d && !only.ole
        : !limited && kind(only) === 'picture')
  const planes: RenderNode[][] = []
  if (!limited) {
    // An authored background image is a real layer. Plain paper travels with the
    // first object. Never split a group or sort by type (both change the composite).
    if (imageBase || !nodes.length) planes.push([])
    if (nodes.length) planes.push(nodes)
    // Split contiguous ranges. Give individual images and changes of type
    // priority over a break within a run of text or shapes.
    const kinds = new Map(nodes.map((node) => [node, kind(node)]))
    while (planes.length < MAX_PLANES) {
      let best = 0,
        plane = 0,
        cut = 0
      for (const [index, range] of planes.entries()) {
        for (let i = 1; i < range.length; i++) {
          const before = kinds.get(range[i - 1])
          const after = kinds.get(range[i])
          const priority =
            before !== after ||
            before === 'picture' ||
            !!range[i - 1].background !== !!range[i].background
              ? nodes.length
              : 0
          const score = priority + Math.min(i, range.length - i)
          if (score > best) {
            best = score
            plane = index
            cut = i
          }
        }
      }
      if (!best) break
      const range = planes[plane]
      planes.splice(plane, 1, range.slice(0, cut), range.slice(cut))
    }
  }
  return { planes, selectable, singleImage, limited }
}

export function layerKind(nodes: RenderNode[]) {
  if (!nodes.length || nodes.every((node) => node.background)) return 'background'
  const first = kind(nodes[0])
  return nodes.every((node) => kind(node) === first) ? first : 'mixed'
}

// The canvases stay at their fitted size throughout the transition. Only the
// camera transform changes. Project a point on each sheet for the upright labels.
export function layerLayout(slide: RenderSlide, w: number, h: number, count: number, dpr: number) {
  const { widthPx, heightPx } = slide
  const fit = Math.min(
    Math.max(1, w - 32) / widthPx,
    Math.max(1, h - 28) / heightPx,
    1280 / Math.max(widthPx, heightPx),
    Math.sqrt(6_000_000 / (count * widthPx * heightPx)) / Math.max(1, dpr),
  )
  const width = widthPx * fit
  const height = heightPx * fit
  const labels = w >= 174 && h >= 142
  const gap = labels ? 84 : 16
  const scale = Math.min(1, (w - 16) / (1.4 * width), (h - gap) / (1.18 * height + 0.3 * width))
  const sw = width * scale
  const sh = height * scale
  const pitch = -10
  const yaw = 38
  const perspective = 5 * Math.max(sw, sh)
  const radians = Math.PI / 180
  const sinX = Math.sin(pitch * radians),
    cosX = Math.cos(pitch * radians)
  const sinY = Math.sin(yaw * radians),
    cosY = Math.cos(yaw * radians)
  const span = Math.min(w - 8, Math.max(290, sw * 1.35))
  const row = Math.min(h / 2 - 18, 0.55 * sh + 0.14 * sw + 20)
  const sheets = Array.from({ length: count }, (_, index) => {
    const offset = count === 1 ? 0 : index / (count - 1) - 0.5
    const z = offset * sw * (0.45 + 0.1 * (count - 1))
    const side = index % 2 ? 1 : -1
    const x = offset * sw * 0.7
    const y = side * sh * 0.4
    const depth = z * cosY - x * sinY
    const k = perspective / (perspective - (y * sinX + depth * cosX))
    return {
      transform: `perspective(${perspective}px) rotateX(${pitch}deg) rotateY(${yaw}deg) translateZ(${z}px) scale(${scale})`,
      pinX: w / 2 + k * (x * cosY + z * sinY),
      pinY: h / 2 + k * (y * cosX - depth * sinX),
      labelX: w / 2 + offset * span * 0.72,
      labelY: h / 2 + side * row,
      labelWidth: Math.min(132, span * 0.27),
    }
  })
  return { width, height, fit, sheets, labels }
}
