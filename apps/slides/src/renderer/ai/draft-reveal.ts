import type Konva from 'konva'
import type { SceneCanvas } from 'konva/lib/Canvas'
import type { RenderSlide } from '@neuprose/pptx-render'
import { layerKind, planSlideLayers } from './slide-layer-preview'

// SlideThumb paints the paper followed by one group per node. Copy each once,
// in paint order. The compositor moves only these temporary, read-only planes.
export function revealDraft(stage: Konva.Stage, slide: RenderSlide) {
  const reduced = window.matchMedia?.('(prefers-reduced-motion: reduce)')
  const layer = stage.getLayers()[0]
  if (document.hidden || reduced?.matches || !layer || !Element.prototype.animate) return
  const children = layer.getChildren()
  const { nodes, heightPx } = slide
  if (children.length !== nodes.length + 1 || nodes.length > 160) return

  // Keep leading stationery in place, including a full-bleed background.
  const start = nodes.findIndex(({ box, background, type }) => {
    if (background) return false
    if (type !== 'shape' && type !== 'text') return true
    return box.y + box.h > heightPx * 0.15 && box.y < heightPx * 0.87 && box.h < heightPx * 0.98
  })
  if (start < 0) return
  const plan = planSlideLayers({ ...slide, nodes: nodes.slice(start) })
  if (plan.limited) return
  const planes = plan.planes.filter((range) => range.length)
  const width = stage.width()
  const height = stage.height()
  const pixelRatio = layer.getCanvas().getPixelRatio()
  // Bound temporary RGBA storage even on high-DPI displays.
  const capacity = Math.floor(8_000_000 / (width * height * pixelRatio ** 2))
  if (capacity < 2) return
  if (planes.length >= capacity) {
    const tail = planes.splice(capacity - 2)
    planes.push(tail.flat())
  }

  // Use the same canvas implementation as the host's Konva instance.
  const Scene = layer.getCanvas().constructor as typeof SceneCanvas
  const paper = layer.getCanvas()._canvas
  const visibility = paper.style.visibility
  const overlay = document.createElement('div')
  overlay.setAttribute('aria-hidden', 'true')
  const animations: Animation[] = []
  const finish = () => {
    if (!overlay.parentNode) return
    reduced?.removeEventListener('change', finish)
    document.removeEventListener('visibilitychange', finish)
    paper.style.visibility = visibility
    overlay.remove()
    for (const animation of animations) animation.cancel()
    for (const canvas of overlay.querySelectorAll('canvas')) canvas.width = 0
  }

  let cursor = 0
  const paint = (count: number) => {
    const plane = new Scene({ width, height, pixelRatio })
    overlay.append(plane._canvas)
    for (let i = 0; i < count; i++) children[cursor++]!.drawScene(plane)
    return plane._canvas
  }
  paint(start + 1)
  for (const [i, range] of planes.entries()) {
    const canvas = paint(range.length)
    const text = layerKind(range) === 'text'
    animations.push(
      canvas.animate(
        [
          { opacity: i ? 0 : 0.24, transform: text ? 'translateY(9px)' : 'translateX(8px)' },
          { opacity: 1, transform: 'none' },
        ],
        { duration: text ? 440 : 540, delay: i * 145, easing: 'cubic-bezier(.2,.7,.2,1)', fill: 'both' },
      ),
    )
  }
  stage.getContent().append(overlay)
  paper.style.visibility = 'hidden'
  reduced?.addEventListener('change', finish)
  document.addEventListener('visibilitychange', finish)
  void Promise.allSettled(animations.map((animation) => animation.finished)).then(finish)
  return finish
}
