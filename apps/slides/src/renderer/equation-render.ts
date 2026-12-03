import { ommlToMathML } from '@neuprose/docx-engine/math'
import type { RenderNode, RenderSlide, ShapeRenderNode } from '@neuprose/pptx-render'

const escape = (s: string) =>
  s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;')
const safeColor = (s: string) => (/^#[0-9a-f]{6}(?:[0-9a-f]{2})?$/i.test(s) ? s : '#000000')

export function equationForeignObject(node: ShapeRenderNode): string {
  if (!node.mathParagraphs) return ''
  const i = node.text?.insets ?? { l: 0, t: 0, r: 0, b: 0 }
  const width = Math.max(1, node.box.w - i.l - i.r),
    height = Math.max(1, node.box.h - i.t - i.b)
  const justify =
    node.text?.anchor === 'bottom'
      ? 'flex-end'
      : node.text?.anchor === 'middle'
        ? 'center'
        : 'flex-start'
  const paragraphs = node.mathParagraphs
    .map(
      (p) =>
        `<div style="text-align:${p.align};margin:0;flex:none;line-height:normal;white-space:pre-wrap;overflow-wrap:anywhere">${p.runs
          .map((r) => {
            const body = r.equation
              ? ommlToMathML(r.equation.omml).replace(
                  /<math display="block">/g,
                  '<math xmlns="http://www.w3.org/1998/Math/MathML" display="inline">',
                )
              : escape(r.text).replace(/\n/g, '<br/>')
            if (r.equation && !body)
              throw new Error('Native equation has no supported MathML representation')
            const size = Math.min(2000, Math.max(1, r.fontSizePx))
            return `<span style="font-size:${size}px;color:${safeColor(r.color)};font-family:&quot;${escape(r.fontFamily.replace(/["\\;{}<>\r\n\f]/g, ''))}&quot;,Cambria Math,math,serif;font-weight:${r.bold ? 'bold' : 'normal'};font-style:${r.italic ? 'italic' : 'normal'}">${body}</span>`
          })
          .join('')}</div>`,
    )
    .join('')
  return `<foreignObject x="${i.l}" y="${i.t}" width="${width}" height="${height}"><div xmlns="http://www.w3.org/1999/xhtml" style="width:100%;height:100%;display:flex;flex-direction:column;justify-content:${justify};overflow:visible">${paragraphs}</div></foreignObject>`
}

export function equationSvg(node: ShapeRenderNode): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${node.box.w}" height="${node.box.h}" viewBox="0 0 ${node.box.w} ${node.box.h}">${equationForeignObject(node)}</svg>`
}
const images = new Map<string, Promise<HTMLImageElement>>()
const loaded = new Map<string, HTMLImageElement>()
export const equationImageKey = (node: ShapeRenderNode) => equationSvg(node)
export const peekEquationImage = (node: ShapeRenderNode) => loaded.get(equationImageKey(node))
export function loadEquationImage(node: ShapeRenderNode): Promise<HTMLImageElement> {
  const key = equationImageKey(node)
  let pending = images.get(key)
  if (!pending) {
    pending = (async () => {
      await document.fonts.ready
      const image = new Image()
      image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(key)}`
      await image.decode()
      loaded.set(key, image)
      return image
    })()
    images.set(key, pending)
    pending.catch(() => images.delete(key))

    if (images.size > 128) {
      const first = images.keys().next().value!
      images.delete(first)
      loaded.delete(first)
    }
  }
  return pending
}
export function mathNodes(nodes: RenderNode[]): ShapeRenderNode[] {
  return nodes.flatMap((node) =>
    node.type === 'group'
      ? mathNodes(node.children)
      : (node.type === 'text' || node.type === 'shape') && node.mathParagraphs
        ? [node]
        : [],
  )
}
export async function prepareSlideEquations(slides: RenderSlide[]): Promise<void> {
  await Promise.all(slides.flatMap((s) => mathNodes(s.nodes)).map(loadEquationImage))
}

export async function verifyFormulaRendering(slides: RenderSlide[]) {
  const nodes = slides.flatMap((s) =>
    mathNodes(s.nodes).map((node) => ({ node, slidePartPath: s.partPath ?? '' })),
  )
  const checks: import('../shared/ipc').FormulaRenderingReceipt['checks'] = []
  for (const { node, slidePartPath } of nodes) {
    const host = document.createElement('div')
    host.style.cssText = 'position:fixed;left:-100000px;top:0;pointer-events:none'
    host.innerHTML = equationSvg(node)
    document.body.append(host)
    try {
      await document.fonts.ready
      const mathElements = [...host.querySelectorAll('math')]
      const frame = host.querySelector('svg')!.getBoundingClientRect()
      const mathBoxes = mathElements.map((m) => {
        const b = m.getBoundingClientRect()
        return { width: b.width, height: b.height }
      })
      const nativeMathLayout = mathElements.every((m) => {
        const b = m.getBoundingClientRect()
        return (
          m.namespaceURI === 'http://www.w3.org/1998/Math/MathML' &&
          b.left >= frame.left - 0.25 &&
          b.top >= frame.top - 0.25 &&
          b.right <= frame.right + 0.25 &&
          b.bottom <= frame.bottom + 0.25
        )
      })
      const image = await loadEquationImage(node)
      const canvas = document.createElement('canvas')
      canvas.width = Math.ceil(node.box.w)
      canvas.height = Math.ceil(node.box.h)
      const context = canvas.getContext('2d')!
      context.drawImage(image, 0, 0)
      const pixels = context.getImageData(0, 0, canvas.width, canvas.height).data
      let nontransparentPixels = 0
      for (let i = 3; i < pixels.length; i += 4) if (pixels[i]) nontransparentPixels++
      const equationCount = node
        .mathParagraphs!.flatMap((p) => p.runs)
        .filter((r) => r.equation).length
      const equationHashes = await Promise.all(
        node
          .mathParagraphs!.flatMap((p) => p.runs)
          .filter((r) => r.equation)
          .map(async (r) => {
            const hash = await crypto.subtle.digest(
              'SHA-256',
              new TextEncoder().encode(r.equation!.omml),
            )
            return [...new Uint8Array(hash)].map((b) => b.toString(16).padStart(2, '0')).join('')
          }),
      )
      checks.push({
        sourceId: node.sourceId,
        ...(node.durableId ? { durableId: node.durableId } : {}),
        slidePartPath,
        equationHashes,
        equationCount,
        mathBoxes,
        nontransparentPixels,
        passed:
          nativeMathLayout &&
          mathBoxes.length === equationCount &&
          mathBoxes.every((b) => b.width > 0 && b.height > 0) &&
          nontransparentPixels > 0,
      })
    } finally {
      host.remove()
    }
  }
  return {
    engine: 'chromium-mathml-v1' as const,
    status: checks.every((c) => c.passed) ? ('passed' as const) : ('failed' as const),
    equationCount: checks.reduce((n, c) => n + c.equationCount, 0),
    checks,
  }
}
