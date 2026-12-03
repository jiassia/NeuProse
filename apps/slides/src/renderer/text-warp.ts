import type { GlyphDraw } from './konva-adapter'

let mctx: CanvasRenderingContext2D | null = null
export function measureGlyph(text: string, g: GlyphDraw): number {
  mctx ??= document.createElement('canvas').getContext('2d')
  if (!mctx) return text.length * g.fontSize * 0.6
  mctx.font = `${g.fontStyle && g.fontStyle !== 'normal' ? g.fontStyle + ' ' : ''}${g.fontSize}px ${g.fontFamily}`
  return mctx.measureText(text).width
}

interface WarpSpec {

  baseline?: (u: number, a: number) => number

  tangent?: boolean

  envelope?: (u: number) => [number, number]

  ring?: 'in' | 'out'

  defAdj: number
}

const bump = (u: number) => 4 * u * (1 - u)
const vee = (u: number) => Math.abs(2 * u - 1)

const WARPS: Record<string, WarpSpec> = {

  textWave1: { baseline: (u, a) => 1.5 * a * Math.sin(2 * Math.PI * u), defAdj: 12500 },
  textWave2: { baseline: (u, a) => -1.5 * a * Math.sin(2 * Math.PI * u), defAdj: 12500 },
  textDoubleWave1: { baseline: (u, a) => 1.5 * a * Math.sin(4 * Math.PI * u), defAdj: 6250 },
  textWave4: { baseline: (u, a) => -1.5 * a * Math.sin(4 * Math.PI * u), defAdj: 6250 },

  textArchUp: { baseline: (u, a) => -a * bump(u), tangent: true, defAdj: 25000 },
  textArchDown: { baseline: (u, a) => a * bump(u), tangent: true, defAdj: 25000 },
  textCurveUp: { baseline: (u, a) => -a * bump(u), tangent: true, defAdj: 45977 },
  textCurveDown: { baseline: (u, a) => a * bump(u), tangent: true, defAdj: 45977 },

  textCanUp: { baseline: (u, a) => -a * bump(u), defAdj: 18750 },
  textCanDown: { baseline: (u, a) => a * bump(u), defAdj: 18750 },

  textInflate: { envelope: (u) => [0.2 - 0.2 * bump(u), 0.8 + 0.2 * bump(u)], defAdj: 12500 },
  textDeflate: { envelope: (u) => [0.28 * bump(u), 1 - 0.28 * bump(u)], defAdj: 12500 },
  textInflateTop: { envelope: (u) => [0.4 - 0.4 * bump(u), 1], defAdj: 12500 },
  textInflateBottom: { envelope: (u) => [0, 0.6 + 0.4 * bump(u)], defAdj: 12500 },
  textDeflateTop: { envelope: (u) => [0.45 * bump(u), 1], defAdj: 12500 },
  textDeflateBottom: { envelope: (u) => [0, 1 - 0.45 * bump(u)], defAdj: 12500 },
  textDeflateInflate: {
    envelope: (u) => {
      const h = 0.3 + 0.7 * vee(u)
      return [0.5 - h / 2, 0.5 + h / 2]
    },
    defAdj: 12500,
  },

  textTriangle: { envelope: (u) => [0.6 - 0.6 * vee(u), 1], defAdj: 50000 },
  textTriangleInverted: { envelope: (u) => [0, 0.4 + 0.6 * vee(u)], defAdj: 50000 },

}

function explode(
  glyphs: GlyphDraw[],
  measure: (text: string, g: GlyphDraw) => number,
): Array<Array<{ g: GlyphDraw; w: number; x: number }>> {
  const byLine = new Map<number, GlyphDraw[]>()
  for (const g of glyphs) {
    const key = Math.round(g.y)
    const arr = byLine.get(key)
    if (arr) arr.push(g)
    else byLine.set(key, [g])
  }
  const lines: Array<Array<{ g: GlyphDraw; w: number; x: number }>> = []
  for (const key of [...byLine.keys()].sort((a, b) => a - b)) {
    const runs = byLine.get(key)!.sort((a, b) => a.x - b.x)
    const line: Array<{ g: GlyphDraw; w: number; x: number }> = []
    let x = 0
    for (const g of runs) {

      let runOff = 0
      for (const ch of [...g.text]) {
        const w = measure(ch, g)
        if (ch.trim()) {
          const cg: GlyphDraw = {
            ...g,
            text: ch,
            letterSpacing: 0,
            highlight: undefined,
            reflection: undefined,
          }

          if (cg.fillLinearGradientStartPoint && cg.fillLinearGradientEndPoint) {
            cg.fillLinearGradientStartPoint = {
              x: cg.fillLinearGradientStartPoint.x - runOff,
              y: cg.fillLinearGradientStartPoint.y,
            }
            cg.fillLinearGradientEndPoint = {
              x: cg.fillLinearGradientEndPoint.x - runOff,
              y: cg.fillLinearGradientEndPoint.y,
            }
          }
          line.push({ g: cg, w, x })
        }
        x += w
        runOff += w
      }
    }
    if (line.length) lines.push(line)
  }
  return lines
}

export function warpGlyphs(
  glyphs: GlyphDraw[],
  boxW: number,
  boxH: number,
  warp: { prst: string; adj?: Record<string, number> },
  measure: (text: string, g: GlyphDraw) => number,
): GlyphDraw[] | null {
  const spec = WARPS[warp.prst]
  if (!spec || boxW <= 1 || boxH <= 1 || !glyphs.length) return null
  const lines = explode(glyphs, measure)
  if (!lines.length) return null
  const adjRaw = warp.adj?.adj ?? warp.adj?.adj1
  const a = ((adjRaw ?? spec.defAdj) / 100000) * boxH

  if (spec.ring) {

    const chars = lines.flat()
    const em = chars[0]!.g.fontSize
    const rx = Math.max(boxW / 2 - em / 2, 1)
    const ry = Math.max(boxH / 2 - em / 2, 1)
    const total = chars.reduce((s, c) => s + c.w, 0)

    const perim = Math.PI * (3 * (rx + ry) - Math.sqrt((3 * rx + ry) * (rx + 3 * ry)))
    const scale = Math.min(Math.max(perim / total, 0.4), 2.2)
    let acc = 0
    const out: GlyphDraw[] = []
    for (const { g, w } of chars) {
      const u = (acc + w / 2) / total
      acc += w
      const th = Math.PI - 2 * Math.PI * u
      const px = boxW / 2 + rx * Math.cos(th)
      const py = boxH / 2 - ry * Math.sin(th)
      const rot = 90 - (th * 180) / Math.PI + (spec.ring === 'out' ? 180 : 0)
      out.push({
        ...g,
        x: px,
        y: py,
        scaleX: scale,
        scaleY: scale,
        offsetX: w / 2,
        offsetY: (g.fontSize * 1.2) / 2,
        rotation: rot,
      })
    }
    return out
  }

  const nLines = lines.length
  const out: GlyphDraw[] = []
  for (const [li, line] of lines.entries()) {
    const lineW = Math.max(
      line.reduce((s, c) => Math.max(s, c.x + c.w), 0),
      1,
    )

    const bandTop = (boxH / nLines) * li
    const bandH = boxH / nLines
    const localH = line[0]!.g.fontSize * 1.2

    const fit = Math.min((boxW / lineW) * 1.18, bandH / localH)
    const x0 = (boxW - lineW * fit) / 2
    for (const { g, w, x } of line) {
      const u = Math.min(Math.max((x + w / 2) / lineW, 0), 1)
      const cx = x0 + (x + w / 2) * fit
      if (spec.envelope) {
        const [t, b] = spec.envelope(u)
        const syChar = Math.max(((b - t) * bandH) / localH, 0.05)
        out.push({
          ...g,
          x: cx,
          y: bandTop + ((t + b) / 2) * bandH,
          scaleX: fit,
          scaleY: syChar,
          rotation: 0,
          offsetX: w / 2,
          offsetY: localH / 2,
        })
      } else {
        const yCenter = bandTop + bandH / 2 + spec.baseline!(u, a)
        const rot = spec.tangent
          ? (Math.atan2(
              spec.baseline!(Math.min(u + 0.02, 1), a) - spec.baseline!(Math.max(u - 0.02, 0), a),
              0.04 * boxW,
            ) *
              180) /
            Math.PI
          : 0
        out.push({
          ...g,
          x: cx,
          y: yCenter,
          scaleX: fit,
          scaleY: fit,
          rotation: rot,
          offsetX: w / 2,
          offsetY: localH / 2,
        })
      }
    }
  }
  return out
}
