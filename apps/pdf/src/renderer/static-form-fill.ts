import type { PDFPageProxy } from 'pdfjs-dist'
import { OPS } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { SignatureData } from './SignatureDialog'

export type StaticFormFillKind = 'text' | 'check' | 'cross'

const SS = 4
const FONT_FAMILY = '-apple-system, "PingFang SC", "Microsoft YaHei", "Segoe UI", sans-serif'

function canvasImage(
  width: number,
  height: number,
  paint: (ctx: CanvasRenderingContext2D) => void,
): Extract<SignatureData, { kind: 'image' }> | null {
  const canvas = document.createElement('canvas')
  canvas.width = Math.ceil(width * SS)
  canvas.height = Math.ceil(height * SS)
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.scale(SS, SS)
  paint(ctx)
  return {
    kind: 'image',
    image: canvas.toDataURL('image/png').split(',')[1] ?? '',
    width,
    height,
  }
}

export function renderStaticFormText(
  source: string,
  fontSize = 14,
  color = '#111111',
  align: CanvasTextAlign = 'left',
): Extract<SignatureData, { kind: 'image' }> | null {
  const text = source.trim()
  if (!text) return null
  const lines = text.split(/\r?\n/)
  const measure = document.createElement('canvas').getContext('2d')
  if (!measure) return null
  measure.font = `${fontSize}px ${FONT_FAMILY}`
  const pad = Math.max(3, fontSize * 0.25)
  const lineHeight = fontSize * 1.25
  const contentWidth = Math.max(...lines.map((line) => measure.measureText(line || ' ').width))
  const width = contentWidth + pad * 2
  const height = lineHeight * lines.length + pad * 2
  return canvasImage(width, height, (ctx) => {
    ctx.font = `${fontSize}px ${FONT_FAMILY}`
    ctx.fillStyle = color
    ctx.textAlign = align
    ctx.textBaseline = 'alphabetic'
    const x = align === 'center' ? width / 2 : align === 'right' ? width - pad : pad
    lines.forEach((line, index) => {
      ctx.fillText(line, x, pad + fontSize + index * lineHeight)
    })
  })
}

export const STATIC_FORM_MARK_SIZE = 12

export function renderStaticFormMark(
  kind: Exclude<StaticFormFillKind, 'text'>,
  size = STATIC_FORM_MARK_SIZE,
  color = '#111111',
): Extract<SignatureData, { kind: 'image' }> | null {
  return canvasImage(size, size, (ctx) => {
    ctx.strokeStyle = color
    ctx.lineWidth = Math.max(1.8, size * 0.11)
    ctx.lineCap = 'round'
    ctx.lineJoin = 'round'
    ctx.beginPath()
    if (kind === 'check') {
      ctx.moveTo(size * 0.14, size * 0.53)
      ctx.lineTo(size * 0.4, size * 0.78)
      ctx.lineTo(size * 0.87, size * 0.2)
    } else {
      ctx.moveTo(size * 0.2, size * 0.2)
      ctx.lineTo(size * 0.8, size * 0.8)
      ctx.moveTo(size * 0.8, size * 0.2)
      ctx.lineTo(size * 0.2, size * 0.8)
    }
    ctx.stroke()
  })
}

type Matrix = [number, number, number, number, number, number]
const mul = (m: Matrix, n: Matrix): Matrix => [
  m[0] * n[0] + m[1] * n[2],
  m[0] * n[1] + m[1] * n[3],
  m[2] * n[0] + m[3] * n[2],
  m[2] * n[1] + m[3] * n[3],
  m[4] * n[0] + m[5] * n[2] + n[4],
  m[4] * n[1] + m[5] * n[3] + n[5],
]
const apply = (m: Matrix, x: number, y: number): [number, number] => [
  m[0] * x + m[2] * y + m[4],
  m[1] * x + m[3] * y + m[5],
]

export async function collectPageBoxShapes(
  page: PDFPageProxy,
): Promise<[number, number, number, number][]> {
  const ops = await page.getOperatorList()
  const shapes: [number, number, number, number][] = []
  let ctm: Matrix = [1, 0, 0, 1, 0, 0]
  const stack: Matrix[] = []
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i]
    const args = ops.argsArray[i] as unknown[]
    switch (fn) {
      case OPS.save:
        stack.push(ctm)
        break
      case OPS.restore:
        ctm = stack.pop() ?? ctm
        break
      case OPS.transform:
        ctm = mul(args as Matrix, ctm)
        break
      case OPS.paintFormXObjectBegin: {
        stack.push(ctm)
        const m = args[0] as Matrix | null
        if (m) ctm = mul(m, ctm)
        break
      }
      case OPS.paintFormXObjectEnd:
        ctm = stack.pop() ?? ctm
        break
      case OPS.constructPath: {
        const minMax = args[2] as number[] | undefined
        const paint = args[0] as number
        if (!minMax || paint === OPS.endPath) break
        const pts = [
          apply(ctm, minMax[0]!, minMax[1]!),
          apply(ctm, minMax[2]!, minMax[1]!),
          apply(ctm, minMax[0]!, minMax[3]!),
          apply(ctm, minMax[2]!, minMax[3]!),
        ]
        const xs = pts.map((p) => p[0])
        const ys = pts.map((p) => p[1])
        const r: [number, number, number, number] = [
          Math.min(...xs),
          Math.min(...ys),
          Math.max(...xs),
          Math.max(...ys),
        ]
        if (Number.isFinite(r[0] + r[1] + r[2] + r[3])) shapes.push(r)
        break
      }
    }
  }
  return shapes
}
