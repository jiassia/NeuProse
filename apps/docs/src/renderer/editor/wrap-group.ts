export interface WrapPicture {
  side: 'left' | 'right'

  x: number
  y: number
  w: number
  h: number

  dist: [number, number, number, number]

  turned?: boolean
}

export interface WrapGroupCss {

  styles: Array<string | null>
}

const px = (v: number): string => `${(Math.round(v * 10) / 10).toFixed(1)}px`

export function wrapGroupCss(pics: readonly WrapPicture[]): WrapGroupCss {
  const styles: Array<string | null> = pics.map(() => null)
  for (const side of ['left', 'right'] as const) {
    const idx = pics.map((p, i) => (p.side === side ? i : -1)).filter((i) => i >= 0)
    if (idx.length < 2) continue
    const rects = idx.map((i) => {
      const p = pics[i]
      return {
        left: p.x - p.dist[0],
        right: p.x + p.w + p.dist[1],
        top: p.y - p.dist[2],
        bottom: p.y + p.h + p.dist[3],
      }
    })
    const boxTop = Math.min(...rects.map((r) => r.top))
    const boxBottom = Math.max(...rects.map((r) => r.bottom))
    const boxLeft = Math.min(...rects.map((r) => r.left))
    const boxRight = Math.max(...rects.map((r) => r.right))

    const leadIdx = idx.find((i) => !pics[i].turned) ?? idx[0]
    const lead = pics[leadIdx]

    const originX = side === 'right' ? boxLeft : 0

    const ys = [...new Set(rects.flatMap((r) => [r.top, r.bottom]))].sort((a, b) => a - b)
    const pts: string[] = []
    for (let i = 0; i + 1 < ys.length; i++) {
      const y0 = ys[i]
      const y1 = ys[i + 1]
      const hit = rects.filter((r) => r.top < y1 && r.bottom > y0)
      const edge =
        side === 'right'
          ? hit.length
            ? Math.min(...hit.map((r) => r.left))
            : boxRight
          : hit.length
            ? Math.max(...hit.map((r) => r.right))
            : boxLeft
      pts.push(`${px(edge - originX)} ${px(y0)}`, `${px(edge - originX)} ${px(y1)}`)
    }
    const far = side === 'right' ? boxRight - originX : 0
    pts.push(`${px(far)} ${px(boxBottom)}`, `${px(far)} ${px(boxTop)}`)

    const leadStyle = [
      'box-sizing:content-box',
      `margin-top:${px(boxTop)}`,
      `margin-left:${px(lead.x - originX)}`,
      side === 'right'
        ? `margin-right:calc(100% - ${px(lead.x + lead.w)})`
        : `margin-right:${px(boxRight - lead.x - lead.w)}`,
      `padding-top:${px(lead.y - boxTop)}`,
      `padding-bottom:${px(boxBottom - lead.y - lead.h)}`,
      `shape-outside:polygon(${pts.join(', ')})`,
      `--obs-top:${px(boxTop)}`,
    ]
    if (lead.turned) leadStyle.push(`transform-origin:50% ${px(lead.y - boxTop + lead.h / 2)}`)
    styles[leadIdx] = leadStyle.join(';')
    for (const i of idx) {
      if (i === leadIdx) continue
      const p = pics[i]
      styles[i] = `position:absolute;float:none;margin:0;left:${px(p.x)};top:${px(p.y)}`
    }
  }
  return { styles }
}
