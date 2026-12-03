import type {
  GroupRenderNode,
  PictureRenderNode,
  RenderNode,
  RenderSlide,
  ShapeRenderNode,
} from '@neuprose/pptx-render'

interface AuditEntry {
  id: string
  type: string
  x: number
  y: number
  w: number
  h: number
  hasText: boolean
  preview: string

  overflowPx: number

  overflowXPx: number
  rotationDeg: number
  srcRect?: { l: number; t: number; r: number; b: number }

  poster: boolean
}

const PREVIEW_MAX = 18

function textPreview(node: ShapeRenderNode): string {
  const t = (node.text?.lines ?? [])
    .map((l) => l.runs.map((r) => r.text).join(''))
    .join(' ')
    .trim()
  return t.length > PREVIEW_MAX ? `${t.slice(0, PREVIEW_MAX)}…` : t
}

const HANGING_PUNCTUATION = new Set([...'，。、．,.：；！？:;!?）」』】〕〉》｝］'])

function collectEntries(nodes: RenderNode[]): AuditEntry[] {
  const out: AuditEntry[] = []
  for (const n of nodes) {
    if (n.decoration) continue
    const { x, y, w, h } = n.box
    let hasText = false
    let preview = ''
    let overflowPx = 0
    let overflowXPx = 0
    if (n.type === 'shape' || n.type === 'text') {
      const sn = n as ShapeRenderNode
      preview = textPreview(sn)
      hasText = preview.length > 0
      if (sn.text && hasText) {
        const inner = h - sn.text.insets.t - sn.text.insets.b
        overflowPx = Math.round(sn.text.contentHeight - inner)
        const innerW = w - sn.text.insets.l - sn.text.insets.r

        if (sn.text.vert) {
          overflowXPx = 0
        } else {

          const lineRight = (ln: (typeof sn.text.lines)[number]): number => {
            let right = -Infinity
            for (const r of ln.runs) right = Math.max(right, r.x + r.widthPx)
            const last = ln.runs[ln.runs.length - 1]
            const chars = last ? [...last.text] : []
            const tail = chars[chars.length - 1]
            if (last && tail && HANGING_PUNCTUATION.has(tail) && last.x + last.widthPx >= right) {
              right -= last.widthPx / chars.length
            }
            return right
          }
          const widest = sn.text.lines.reduce((acc, ln) => Math.max(acc, lineRight(ln)), -Infinity)
          overflowXPx = Math.round(Number.isFinite(widest) ? widest - innerW : 0)
        }
      }
    } else if (n.type === 'group') {

      hasText = groupHasText(n as GroupRenderNode)
      preview = '(group)'
    }
    const pic = n.type === 'picture' ? (n as PictureRenderNode) : undefined
    out.push({
      id: n.sourceId,
      type: n.type,
      x,
      y,
      w,
      h,
      hasText,
      preview,
      overflowPx,
      overflowXPx,
      rotationDeg: n.box.rotationDeg,
      ...(pic?.srcRect ? { srcRect: pic.srcRect } : {}),
      poster: Boolean(pic?.media),
    })
  }
  return out
}

function groupHasText(g: GroupRenderNode): boolean {
  for (const c of g.children) {
    if (c.type === 'group') {
      if (groupHasText(c as GroupRenderNode)) return true
    } else if (c.type === 'shape' || c.type === 'text') {
      const t = (c as ShapeRenderNode).text?.lines ?? []
      if (t.some((l) => l.runs.some((r) => r.text.trim()))) return true
    }
  }
  return false
}

const MEDIA_TYPES = new Set(['picture', 'table', 'chart', 'placeholder-chip'])

function isContent(e: AuditEntry): boolean {
  return e.hasText || MEDIA_TYPES.has(e.type)
}

function label(e: AuditEntry, idOf: (sourceId: string) => string): string {
  const id = idOf(e.id)
  return e.preview && e.preview !== '(group)' ? `${id}"${e.preview}"` : `${id}(${e.type})`
}

const EDGE_TOLERANCE_PX = 8
const OVERFLOW_TOLERANCE_PX = 4

const OVERLAP_RATIO = 0.12

const OVERLAP_MIN_AREA = 400

const BACKGROUND_AREA_RATIO = 0.7
const MAX_ISSUES = 12
const ISSUE_RESERVE = 2

const SUGGEST_SLACK_PX = 4
const EMU_PER_PX = 9525

const DISTORTION_TOLERANCE = 0.05

const MIN_PICTURE_SIDE_PX = 24

export type AuditCode =
  | 'out_of_bounds'
  | 'off_slide'
  | 'text_overflow'
  | 'text_overflow_width'
  | 'overlap'
  | 'picture_distorted'

export interface PictureSize {
  w: number
  h: number
}

export interface AuditOptions {

  pictureSize?: (sourceId: string) => PictureSize | undefined
}

export interface AuditBox {
  x: number
  y: number
  w: number
  h: number
}

export interface AuditSuggest {
  op: 'setTransform'
  target: { slide?: number | string; el: string }
  box: { x: number; y: number; cx: number; cy: number }
  rotDeg?: number
}

export interface AuditFinding {
  code: AuditCode
  level: 'error' | 'warning'

  el: string
  els?: string[]
  message: string

  box: AuditBox

  overflowPx?: number

  expected_ratio?: number
  actual_ratio?: number
  distortion_pct?: number
  suggest?: AuditSuggest
}

interface Distortion {
  expected: number
  actual: number
  pct: number

  w: number
  h: number
}

function distortionOf(e: AuditEntry, size: PictureSize): Distortion | undefined {
  if (e.w <= 0 || e.h <= 0) return undefined
  const sr = e.srcRect ?? { l: 0, t: 0, r: 0, b: 0 }
  const srcW = size.w * (1 - sr.l - sr.r)
  const srcH = size.h * (1 - sr.t - sr.b)
  if (srcW <= 0 || srcH <= 0) return undefined
  const expected = srcW / srcH
  const actual = e.w / e.h
  const pct = Math.abs(actual / expected - 1) * 100
  if (pct <= DISTORTION_TOLERANCE * 100) return undefined
  const keepW = { w: e.w, h: e.w / expected }
  const keepH = { w: e.h * expected, h: e.h }

  const shrink = actual > expected ? keepH : keepW
  const grow = shrink === keepH ? keepW : keepH
  const fit = Math.min(shrink.w, shrink.h) < MIN_PICTURE_SIDE_PX ? grow : shrink
  return { expected, actual, pct, ...fit }
}

export function auditSlideLayout(
  slide: RenderSlide,
  idOf: (sourceId: string) => string = (id) => id,
  opts: AuditOptions = {},
): string[] {
  return auditSlideFindings(slide, idOf, opts).map((f) => f.message)
}

export function auditSlideFindings(
  slide: RenderSlide,
  idOf: (sourceId: string) => string = (id) => id,
  opts: AuditOptions = {},
): AuditFinding[] {
  const entries = collectEntries(slide.nodes)
  const findings: AuditFinding[] = []
  const budgetFor = (laterCategories: number): number =>
    MAX_ISSUES - laterCategories * ISSUE_RESERVE
  const W = slide.widthPx
  const H = slide.heightPx
  const boxOf = (e: AuditEntry): AuditBox => ({ x: e.x, y: e.y, w: e.w, h: e.h })

  const offSlide = (e: AuditEntry): boolean => e.x + e.w < 0 || e.y + e.h < 0 || e.x > W || e.y > H
  const distortions = new Map<AuditEntry, Distortion>()
  if (opts.pictureSize) {
    for (const e of entries) {
      if (e.type !== 'picture' || e.poster) continue
      const size = opts.pictureSize(e.id)
      const d = size && distortionOf(e, size)
      if (d) distortions.set(e, d)
    }
  }
  const outside = (e: AuditEntry, tolerance = EDGE_TOLERANCE_PX): string[] => {
    const parts: string[] = []
    if (e.x < -tolerance) parts.push(`${Math.round(-e.x)}px past the left edge`)
    if (e.y < -tolerance) parts.push(`${Math.round(-e.y)}px past the top edge`)
    if (e.x + e.w > W + tolerance) parts.push(`${Math.round(e.x + e.w - W)}px past the right edge`)
    if (e.y + e.h > H + tolerance) parts.push(`${Math.round(e.y + e.h - H)}px past the bottom edge`)
    return parts
  }

  interface Plan {
    suggest?: AuditSuggest
    grewW: boolean
    grewH: boolean
  }
  const plans = new Map<AuditEntry, Plan>()
  const planFor = (e: AuditEntry): Plan => {
    const cached = plans.get(e)
    if (cached) return cached

    const wantW =
      e.w + (e.overflowXPx > OVERFLOW_TOLERANCE_PX ? e.overflowXPx + SUGGEST_SLACK_PX : 0)
    const wantH = e.h + (e.overflowPx > OVERFLOW_TOLERANCE_PX ? e.overflowPx + SUGGEST_SLACK_PX : 0)
    const grewW = wantW > e.w && wantW <= W
    const grewH = wantH > e.h && wantH <= H
    let w = Math.min(grewW ? wantW : e.w, W)
    let h = Math.min(grewH ? wantH : e.h, H)
    let x = e.x
    let y = e.y
    const fit = distortions.get(e)
    if (fit) {

      const scale = Math.min(1, W / fit.w, H / fit.h)
      w = fit.w * scale
      h = fit.h * scale
      x = e.x + (e.w - w) / 2
      y = e.y + (e.h - h) / 2
    }
    const box = { x: clamp(x, 0, W - w), y: clamp(y, 0, H - h), w, h }
    const same = box.x === e.x && box.y === e.y && box.w === e.w && box.h === e.h
    const plan: Plan = {
      grewW,
      grewH,
      ...(same
        ? {}
        : {
            suggest: {
              op: 'setTransform' as const,
              target: { el: idOf(e.id) },
              box: {
                x: Math.round(box.x * EMU_PER_PX),
                y: Math.round(box.y * EMU_PER_PX),
                cx: Math.round(box.w * EMU_PER_PX),
                cy: Math.round(box.h * EMU_PER_PX),
              },
              ...(e.rotationDeg ? { rotDeg: e.rotationDeg } : {}),
            },
          }),
    }
    plans.set(e, plan)
    return plan
  }
  const withSuggest = (e: AuditEntry, when: (plan: Plan) => boolean = () => true) => {
    const plan = planFor(e)
    return plan.suggest && when(plan) ? { suggest: plan.suggest } : {}
  }

  for (const e of entries) {
    if (findings.length >= budgetFor(3)) break
    const off = offSlide(e)
    const parts = off ? outside(e, 0) : outside(e)
    if (!parts.length) continue
    findings.push({
      code: off ? 'off_slide' : 'out_of_bounds',
      level: 'error',
      el: idOf(e.id),
      message: off
        ? `Off slide: ${label(e, idOf)} lies entirely outside the slide (${parts.join(', ')})`
        : `Out of bounds: ${label(e, idOf)} ${parts.join(', ')}`,
      box: boxOf(e),
      ...withSuggest(e),
    })
  }

  for (const e of entries) {
    if (findings.length >= budgetFor(2)) break
    if (e.overflowPx > OVERFLOW_TOLERANCE_PX) {
      findings.push({
        code: 'text_overflow',
        level: 'error',
        el: idOf(e.id),
        message: `Text overflow: ${label(e, idOf)} content exceeds the box height by ${e.overflowPx}px (make the box taller or reduce the font size)`,
        box: boxOf(e),
        overflowPx: e.overflowPx,
        ...withSuggest(e, (plan) => plan.grewH),
      })
    }
  }

  for (const e of entries) {
    if (findings.length >= budgetFor(1)) break
    if (e.overflowXPx > OVERFLOW_TOLERANCE_PX) {
      findings.push({
        code: 'text_overflow_width',
        level: 'warning',
        el: idOf(e.id),
        message: `Text overflow (width): ${label(e, idOf)} content exceeds the box width by ${e.overflowXPx}px (widen the box, reduce the font size, or turn on wrapping)`,
        box: boxOf(e),
        overflowPx: e.overflowXPx,
        ...withSuggest(e, (plan) => plan.grewW),
      })
    }
  }

  for (const [e, d] of distortions) {

    if (findings.length >= budgetFor(1)) break
    findings.push({
      code: 'picture_distorted',
      level: 'warning',
      el: idOf(e.id),
      message: `Picture distorted: ${label(e, idOf)} box aspect ${d.actual.toFixed(3)} vs source ${d.expected.toFixed(3)} (${d.pct.toFixed(1)}% off; resize one side or crop)`,
      box: boxOf(e),
      expected_ratio: round3(d.expected),
      actual_ratio: round3(d.actual),
      distortion_pct: Math.round(d.pct * 10) / 10,
      ...withSuggest(e),
    })
  }

  const content = entries.filter((e) => isContent(e) && e.w * e.h < W * H * BACKGROUND_AREA_RATIO)
  for (let i = 0; i < content.length; i++) {
    for (let j = i + 1; j < content.length; j++) {
      const a = content[i]!
      const b = content[j]!

      if (!a.hasText && !b.hasText) continue
      const ix = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)
      const iy = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y)
      if (ix <= 0 || iy <= 0) continue
      const inter = ix * iy
      const minArea = Math.min(a.w * a.h, b.w * b.h)
      if (inter < OVERLAP_MIN_AREA || inter < minArea * OVERLAP_RATIO) continue
      findings.push({
        code: 'overlap',
        level: 'warning',
        el: idOf(a.id),
        els: [idOf(a.id), idOf(b.id)],
        message: `Overlap: ${label(a, idOf)} and ${label(b, idOf)} intersect by ${Math.round(ix)}×${Math.round(iy)}px`,
        box: boxOf(a),
      })
      if (findings.length >= budgetFor(0)) break
    }
    if (findings.length >= budgetFor(0)) break
  }

  return findings.slice(0, MAX_ISSUES)
}

const CJK_CHAR = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u

interface CjkOrphanWrapFinding {
  code: 'cjk_orphan_wrap'
  level: 'warning'
  el: string
  els: string[]
  box: AuditBox
  message: string
  suggest: { guidance: string }
}

export function auditCjkOrphanWraps(slide: RenderSlide): CjkOrphanWrapFinding[] {
  const findings: CjkOrphanWrapFinding[] = []
  for (const node of slide.nodes) {
    if (node.decoration || (node.type !== 'text' && node.type !== 'shape')) continue
    const text = node.text
    if (!text?.wrap || text.vert) continue
    const { lines } = text
    let start = 0
    let hasExplicitBreak = false
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i]!

      hasExplicitBreak ||= line.softBreakAfter != null
      if (i + 1 < lines.length && !lines[i + 1]!.paraStart) continue
      if (i > start && !hasExplicitBreak) {
        const tail = line.runs.filter((run) => !run.isBullet).map((run) => run.text).join('').trim()
        const tailLength = [...tail].length
        const preceding = lines[i - 1]!.runs.filter((run) => !run.isBullet).map((run) => run.text).join('')
        const precedingLength = (preceding.match(/[\p{L}\p{N}]/gu) ?? []).length
        const colonPhrase = /[：:]([\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]{1,4})\s*$/u.exec(preceding)
        const shortTail = tailLength <= 2 || (tailLength === 3 && precedingLength >= 8)
        if (CJK_CHAR.test(tail) && (shortTail || colonPhrase)) {
          const { x, y, w, h } = node.box
          const message = colonPhrase
            ? 'Automatic wrapping split a CJK phrase after a colon. '
            : `Automatic wrapping left a ${tailLength}-character CJK tail on the last line. `
          const guidance = colonPhrase
            ? 'Widen the text box to at least 520 pt, or insert an explicit \\n immediately after the colon (e.g. "Neuprose 2.0：\\n重塑多模态智能办公").'
            : 'Widen the text box (aim for at least 520 pt for a 36-40 pt Chinese title), or insert an explicit \\n at a natural phrase boundary where exact-text requirements allow it (e.g. "Neuprose 2.0：\\n重塑多模态智能办公").'
          findings.push({
            code: 'cjk_orphan_wrap',
            level: 'warning',
            el: node.sourceId,
            els: [node.sourceId],
            box: { x, y, w, h },
            message: message + guidance,
            suggest: { guidance },
          })
          if (findings.length >= MAX_ISSUES) return findings
        }
      }
      start = i + 1
      hasExplicitBreak = false
    }
  }
  return findings
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value))
}

function round3(value: number): number {
  return Math.round(value * 1000) / 1000
}

export interface SlideBalanceReport {
  readonly passed: boolean
  readonly whitespaceRatio: number
  readonly marginViolations: readonly {
    readonly el: string
    readonly edges: readonly ('left' | 'top' | 'right' | 'bottom')[]
  }[]
  readonly findings: readonly string[]
}

export function auditSlideBalance(
  slide: RenderSlide,
  idOf: (sourceId: string) => string = (id) => id,
  opts: { minMarginPx?: number; minWhitespaceRatio?: number } = {},
): SlideBalanceReport {
  const minMarginPx = opts.minMarginPx ?? 24
  const minWhitespaceRatio = opts.minWhitespaceRatio ?? 0.2
  const W = slide.widthPx
  const H = slide.heightPx
  const slideArea = Math.max(1, W * H)
  const entries = collectEntries(slide.nodes).filter(
    (e) => e.w * e.h < slideArea * BACKGROUND_AREA_RATIO,
  )
  const marginViolations: { el: string; edges: ('left' | 'top' | 'right' | 'bottom')[] }[] = []
  let occupiedArea = 0
  for (const e of entries) {
    occupiedArea += Math.max(0, e.w) * Math.max(0, e.h)
    const edges: ('left' | 'top' | 'right' | 'bottom')[] = []
    if (e.x < minMarginPx) edges.push('left')
    if (e.y < minMarginPx) edges.push('top')
    if (e.x + e.w > W - minMarginPx) edges.push('right')
    if (e.y + e.h > H - minMarginPx) edges.push('bottom')
    if (edges.length > 0 && isContent(e)) {
      marginViolations.push({ el: idOf(e.id), edges })
    }
  }
  const whitespaceRatio = Math.max(0, Math.min(1, 1 - Math.min(1, occupiedArea / slideArea)))
  const findings: string[] = []
  for (const mv of marginViolations) {
    findings.push(`Safe margin (<${minMarginPx}px) infringed by ${mv.el} on ${mv.edges.join(', ')}`)
  }
  if (whitespaceRatio < minWhitespaceRatio) {
    findings.push(
      `Low whitespace ratio (${(whitespaceRatio * 100).toFixed(1)}% < ${(minWhitespaceRatio * 100).toFixed(0)}% minimum)`,
    )
  }
  return {
    passed: findings.length === 0,
    whitespaceRatio: Math.round(whitespaceRatio * 1000) / 1000,
    marginViolations,
    findings,
  }
}

export function formatAudit(issues: string[], round?: string): string {
  if (issues.length === 0)
    return '\n<layout-audit>✅ Passed: no overlap/out-of-bounds/text overflow.</layout-audit>'
  const head = `\n<layout-audit>⚠️ Found ${issues.length} issue(s):\n`
  const body = issues.map((s) => `- ${s}`).join('\n')
  const tail = round
    ? `\n${round}\n</layout-audit>`
    : "\n→ Immediately write another execute_slide_script to fix these issues (don't stop, don't ask the user, don't declare completion). els reflects the new positions after the last apply; compute from it directly. At most 2 fix rounds; only if still unresolved tell the user honestly.\n</layout-audit>"
  return head + body + tail
}
