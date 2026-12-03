export const DARK_PAPER_HEX = '#1e1e1e'
const PAPER_FLOOR = 0x1e / 255

const M = [
  [0.333, -0.667, -0.667],
  [-0.667, 0.333, -0.667],
  [-0.667, -0.667, 0.333],
] as const

const cache = new Map<string, string>()

function clamp01(v: number): number {
  return v > 1 ? 1 : v < 0 ? 0 : v
}

function remapRgb(r: number, g: number, b: number): [number, number, number] {
  const inv = M.map((row) => clamp01(row[0] * r + row[1] * g + row[2] * b + 1))

  return inv.map((c) => PAPER_FLOOR + c * (1 - PAPER_FLOOR)) as [number, number, number]
}

function hex2(v: number): string {
  return Math.round(clamp01(v) * 255)
    .toString(16)
    .padStart(2, '0')
}

interface Parsed {
  r: number
  g: number
  b: number

  alpha?: string
}

const HEX_RE = /^#?([0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/i
const RGB_RE =
  /^rgba?\(\s*([\d.]+)\s*[, ]\s*([\d.]+)\s*[, ]\s*([\d.]+)\s*(?:[,/]\s*([\d.]+%?)\s*)?\)$/i

function parse(css: string): Parsed | null {
  const s = css.trim()
  const hex = HEX_RE.exec(s)
  if (hex) {
    let h = hex[1]
    if (h.length <= 4) h = [...h].map((c) => c + c).join('')
    const n = parseInt(h.slice(0, 6), 16)
    const out: Parsed = {
      r: ((n >> 16) & 255) / 255,
      g: ((n >> 8) & 255) / 255,
      b: (n & 255) / 255,
    }
    if (h.length === 8) out.alpha = h.slice(6, 8)
    return out
  }
  const rgb = RGB_RE.exec(s)
  if (rgb) {
    const out: Parsed = {
      r: Number(rgb[1]) / 255,
      g: Number(rgb[2]) / 255,
      b: Number(rgb[3]) / 255,
    }
    if (rgb[4] !== undefined) out.alpha = rgb[4]
    return out
  }
  return null
}

export function darkPageColor(css: string): string {
  const hit = cache.get(css)
  if (hit !== undefined) return hit
  const p = parse(css)
  let out = css
  if (p) {
    const [r, g, b] = remapRgb(p.r, p.g, p.b)
    if (p.alpha === undefined) out = `#${hex2(r)}${hex2(g)}${hex2(b)}`
    else if (/^[0-9a-f]{2}$/i.test(p.alpha) && /^#?[0-9a-f]{8}$/i.test(css.trim()))
      out = `#${hex2(r)}${hex2(g)}${hex2(b)}${p.alpha}`
    else
      out = `rgb(${Math.round(r * 255)} ${Math.round(g * 255)} ${Math.round(b * 255)} / ${p.alpha})`
  }
  cache.set(css, out)
  return out
}

export function darkPageBorderCss(borderCss: string): string {
  return borderCss.replace(/#[0-9a-f]{3,8}\b|rgba?\([^)]*\)/gi, (m) => darkPageColor(m))
}

export function dkColor(hex: string): string {
  return `--dk-c:${darkPageColor(hex)}`
}

export function dkBackground(css: string): string {
  return `--dk-bg:${darkPageColor(css)}`
}

export function dkBackgroundImage(css: string): string {
  return `--dk-bgi:${darkPageBorderCss(css)}`
}

export type DkBorderSide = 't' | 'r' | 'b' | 'l'

export function dkBorder(side: DkBorderSide, borderCss: string): string {
  return `--dk-b-${side}:${darkPageBorderCss(borderCss)}`
}

export function dkTableBorders(docBorderDecls: string[]): string[] {
  const out: string[] = []
  for (const decl of docBorderDecls) {
    const m = /^--doc-b-([trblhv]):(.*)$/.exec(decl)
    if (m) out.push(`--dk-tb-${m[1]}:${darkPageBorderCss(m[2])}`)
  }
  return out
}

export const DK_SIDE: Record<'top' | 'right' | 'bottom' | 'left', DkBorderSide> = {
  top: 't',
  right: 'r',
  bottom: 'b',
  left: 'l',
}

export function setDkColor(el: HTMLElement, hex: string): void {
  el.style.setProperty('--dk-c', darkPageColor(hex))
}

export function setDkBackground(el: HTMLElement, css: string): void {
  el.style.setProperty('--dk-bg', darkPageColor(css))
}

export function setDkBorder(el: HTMLElement, side: DkBorderSide, borderCss: string): void {
  el.style.setProperty(`--dk-b-${side}`, darkPageBorderCss(borderCss))
}

export function setDkBackgroundImage(el: HTMLElement, css: string): void {
  el.style.setProperty('--dk-bgi', darkPageBorderCss(css))
}

export function dkStyleProps(twins: {
  color?: string
  background?: string
  backgroundImage?: string
  borders?: Partial<Record<DkBorderSide, string>>
}): Record<string, string> {
  const out: Record<string, string> = {}
  if (twins.color) out['--dk-c'] = darkPageColor(twins.color)
  if (twins.background) out['--dk-bg'] = darkPageColor(twins.background)
  if (twins.backgroundImage) out['--dk-bgi'] = darkPageBorderCss(twins.backgroundImage)
  for (const [side, css] of Object.entries(twins.borders ?? {})) {
    if (css) out[`--dk-b-${side}`] = darkPageBorderCss(css)
  }
  return out
}
