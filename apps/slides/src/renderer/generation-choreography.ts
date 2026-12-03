import type Konva from 'konva'
import type { RenderNode, ShapeRenderNode, TableRenderNode } from '@neuprose/pptx-render'
import { isConnectorNode } from './konva-adapter'

export type ChoreographyRole =
  | 'background'
  | 'container'
  | 'title'
  | 'body'
  | 'image'
  | 'chart_table'
  | 'connector_deco'

export const CHOREOGRAPHY_ROLE_ORDER: readonly ChoreographyRole[] = [
  'background',
  'container',
  'image',
  'title',
  'body',
  'chart_table',
  'connector_deco',
] as const

const ROLE_RANK: Record<ChoreographyRole, number> = {
  background: 0,
  container: 1,
  image: 2,
  title: 3,
  body: 4,
  chart_table: 5,
  connector_deco: 6,
}

const ROLE_BASE_DELAY_MS: Record<ChoreographyRole, number> = {
  background: 0,
  container: 50,
  image: 90,
  title: 120,
  body: 160,
  chart_table: 180,
  connector_deco: 210,
}

export interface ChoreographyConfig {

  staggerStepMs: number

  maxBatchDurationMs: number

  maxConcurrentTweens: number

  reducedMotionCrossfadeMs: number

  durationsMs: Record<ChoreographyRole, number>

  titleLiftPx: number

  bodyLiftPx: number

  containerOvershoot: number

  containerInitialScale: number

  imageInitialScale: number

  imageInitialBlurRadius: number

  backgroundInitialBlurRadius: number

  backgroundInitialScale: number

  chartGrowInitialScaleY: number

  tableRowStaggerMs: number

  bodyLineStaggerMs: number
}

export const CHOREOGRAPHY_CONFIG: ChoreographyConfig = {
  staggerStepMs: 48,
  maxBatchDurationMs: 840,
  maxConcurrentTweens: 24,

  reducedMotionCrossfadeMs: 0,
  durationsMs: {
    background: 220,
    container: 260,
    image: 340,
    title: 240,
    body: 220,
    chart_table: 280,
    connector_deco: 220,
  },
  titleLiftPx: 8,
  bodyLiftPx: 5,
  containerOvershoot: 1.012,
  containerInitialScale: 0.97,
  imageInitialScale: 1.035,

  imageInitialBlurRadius: 10,
  backgroundInitialBlurRadius: 0,
  backgroundInitialScale: 1.015,
  chartGrowInitialScaleY: 0.96,
  tableRowStaggerMs: 22,
  bodyLineStaggerMs: 36,
}

export interface ChoreographySlideSize {
  widthPx: number
  heightPx: number
}

export interface ChoreographyPlanItem {
  node: RenderNode
  role: ChoreographyRole
  orderIndex: number
  delayMs: number
  durationMs: number
}

export interface ComputeChoreographyOptions {
  slideSize?: ChoreographySlideSize
  reducedMotion?: boolean
  config?: Partial<ChoreographyConfig>
}

function mergeConfig(override?: Partial<ChoreographyConfig>): ChoreographyConfig {
  if (!override) return CHOREOGRAPHY_CONFIG
  return {
    ...CHOREOGRAPHY_CONFIG,
    ...override,
    durationsMs: {
      ...CHOREOGRAPHY_CONFIG.durationsMs,
      ...(override.durationsMs ?? {}),
    },
  }
}

function getMaxFontSizePx(shape: ShapeRenderNode): number {
  let max = 0
  for (const line of shape.text?.lines ?? []) {
    for (const run of line.runs) {
      if (run.fontSizePx > max) max = run.fontSizePx
    }
  }
  return max
}

function hasVisibleText(shape: ShapeRenderNode): boolean {
  for (const line of shape.text?.lines ?? []) {
    for (const run of line.runs) {
      if (run.text.trim().length > 0) return true
    }
  }
  return false
}

export function classifyNodeRole(
  node: RenderNode,
  slideSize?: ChoreographySlideSize,
): ChoreographyRole {
  if (node.background) return 'background'

  const slideArea = slideSize ? Math.max(1, slideSize.widthPx * slideSize.heightPx) : 960 * 540
  const nodeArea = Math.max(0, node.box.w) * Math.max(0, node.box.h)

  if (node.type === 'chart' || node.type === 'table') {
    return 'chart_table'
  }

  if (node.type === 'picture') {
    if (nodeArea >= slideArea * 0.85 && !node.sourceId.includes('img')) {
      return 'background'
    }
    return 'image'
  }

  if (isConnectorNode(node)) {
    return 'connector_deco'
  }

  if (node.decoration) {
    if (nodeArea >= slideArea * 0.78) return 'background'
    return 'connector_deco'
  }

  if (node.type === 'group' || node.type === 'placeholder-chip') {
    return 'container'
  }

  if (node.type === 'shape' || node.type === 'text') {
    const shape = node as ShapeRenderNode
    const ph = shape.placeholder?.toLowerCase() ?? ''
    if (ph === 'title' || ph === 'ctrtitle' || ph === 'subtitle') {
      return 'title'
    }
    if (ph === 'body' || ph === 'obj') {
      return 'body'
    }

    const hasText = hasVisibleText(shape)
    if (!hasText) {
      const minDim = Math.min(node.box.w, node.box.h)
      const maxDim = Math.max(node.box.w, node.box.h)
      if (nodeArea >= slideArea * 0.82) return 'background'
      if ((minDim <= 8 && maxDim >= 24) || (node.box.w <= 24 && node.box.h <= 24)) {
        return 'connector_deco'
      }
      return 'container'
    }

    const idHint = `${node.id} ${node.sourceId}`.toLowerCase()
    const maxFontPx = getMaxFontSizePx(shape)
    const slideH = slideSize?.heightPx ?? 540
    const hasContainerChrome = shape.fill.kind !== 'none' || !!shape.stroke

    if (
      /\b(title|heading|headline|header)\b/.test(idHint) ||
      idHint.includes('title-') ||
      idHint.includes('-title') ||
      maxFontPx >= 24 ||
      (!hasContainerChrome && node.box.y <= slideH * 0.28 && maxFontPx >= 18)
    ) {
      return 'title'
    }

    if (node.type === 'text' || shape.txBox || !hasContainerChrome) {
      return 'body'
    }

    return 'container'
  }

  return 'container'
}

export function sortNodesForChoreography(
  nodes: readonly RenderNode[],
  slideSize?: ChoreographySlideSize,
): Array<{ node: RenderNode; role: ChoreographyRole }> {
  return nodes
    .map((node, index) => ({
      node,
      role: classifyNodeRole(node, slideSize),
      index,
    }))
    .sort((a, b) => {
      const roleDiff = ROLE_RANK[a.role] - ROLE_RANK[b.role]
      if (roleDiff !== 0) return roleDiff
      const yDiff = a.node.box.y - b.node.box.y
      if (yDiff !== 0) return yDiff
      const xDiff = a.node.box.x - b.node.box.x
      if (xDiff !== 0) return xDiff
      return a.index - b.index
    })
    .map(({ node, role }) => ({ node, role }))
}

export function computeChoreographyPlan(
  nodes: readonly RenderNode[],
  options: ComputeChoreographyOptions = {},
): ChoreographyPlanItem[] {
  if (nodes.length === 0) return []
  const config = mergeConfig(options.config)
  const reduced = options.reducedMotion ?? false
  const sorted = sortNodesForChoreography(nodes, options.slideSize)

  if (reduced) {
    return sorted.map(({ node, role }, orderIndex) => ({
      node,
      role,
      orderIndex,
      delayMs: 0,
      durationMs: 0,
    }))
  }

  const cap = Math.max(120, config.maxBatchDurationMs)
  const roleSeen = new Map<ChoreographyRole, number>()
  const rawEntries = sorted.map(({ node, role }, orderIndex) => {
    const siblingIndex = roleSeen.get(role) ?? 0
    roleSeen.set(role, siblingIndex + 1)
    const siblingStep = role === 'container' ? config.staggerStepMs : Math.round(config.staggerStepMs * 0.75)
    const idealDelay = ROLE_BASE_DELAY_MS[role] + siblingIndex * siblingStep
    const rawDuration = config.durationsMs[role]
    return { node, role, orderIndex, idealDelay, rawDuration }
  })

  const maxIdealDelay = rawEntries.reduce((m, item) => Math.max(m, item.idealDelay), 0)
  const maxDelayBudget = Math.max(0, cap - 220)
  const delayScale = maxIdealDelay > maxDelayBudget && maxIdealDelay > 0 ? maxDelayBudget / maxIdealDelay : 1

  return rawEntries.map(({ node, role, orderIndex, idealDelay, rawDuration }) => {
    const delayMs = Math.min(Math.round(idealDelay * delayScale), Math.max(0, cap - 80))
    const durationMs = Math.max(80, Math.min(rawDuration, cap - delayMs))
    return {
      node,
      role,
      orderIndex,
      delayMs,
      durationMs,
    }
  })
}

export function isReducedMotionPreferred(): boolean {
  if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return false
  return window.matchMedia('(prefers-reduced-motion: reduce)').matches
}

const EASINGS = {
  Linear: (t: number, b: number, c: number, d: number) => (c * t) / Math.max(1e-6, d) + b,
  EaseOut: (t: number, b: number, c: number, d: number) => {
    const u = t / Math.max(1e-6, d) - 1
    return c * (u * u * u + 1) + b
  },
  EaseInOut: (t: number, b: number, c: number, d: number) => {
    let u = t / Math.max(1e-6, d / 2)
    if (u < 1) return (c / 2) * u * u + b
    u -= 1
    return (-c / 2) * (u * (u - 2) - 1) + b
  },
}

function makeOvershootEase(overshoot: number): (t: number, b: number, c: number, d: number) => number {
  const s = Math.max(0.4, (overshoot - 1) * 48)
  return (t, b, c, d) => {
    const u = t / Math.max(1e-6, d) - 1
    return c * (u * u * ((s + 1) * u + s) + 1) + b
  }
}

export interface TweenLike {
  play(): void
  destroy(): void
}

export type KonvaBlurFilter = NonNullable<Parameters<Konva.Node['filters']>[0]>[number]

export interface ChoreographyKonvaRuntime {
  Tween: new (config: Konva.TweenConfig) => TweenLike
  Blur?: KonvaBlurFilter | undefined
}

let registeredKonvaRuntime: ChoreographyKonvaRuntime | null = null

export function setChoreographyKonvaRuntime(runtime: ChoreographyKonvaRuntime | null): void {
  registeredKonvaRuntime = runtime
}

export interface EntranceTargetInput {
  item?: ChoreographyPlanItem
  group: Konva.Group
  renderNode: RenderNode
}

export interface ChoreographyStats {
  activeCount: number
  queuedCount: number
  totalScheduled: number
  cancelledCount: number
}

type RestoreAction = () => void

interface ActiveEntry {
  key: string
  slideKey: string
  nodeId: string
  tweens: TweenLike[]
  restore: RestoreAction
  layer: Konva.Layer | null
}

interface PendingEntry {
  key: string
  slideKey: string
  nodeId: string
  start: () => void
  restore: RestoreAction
  layer: Konva.Layer | null
  timerId: ReturnType<typeof setTimeout> | null
}

export interface ChoreographyControllerOptions {
  config?: Partial<ChoreographyConfig>
  tweenFactory?: (config: Konva.TweenConfig) => TweenLike
  blurFilter?: KonvaBlurFilter
}

function defaultTweenFactory(config: Konva.TweenConfig): TweenLike {
  if (!registeredKonvaRuntime?.Tween) {
    throw new Error('Konva Tween runtime not registered; call setChoreographyKonvaRuntime first.')
  }
  return new registeredKonvaRuntime.Tween(config)
}

function approxPolylineLength(points: number[]): number {
  let len = 0
  for (let i = 2; i < points.length; i += 2) {
    const dx = (points[i] ?? 0) - (points[i - 2] ?? 0)
    const dy = (points[i + 1] ?? 0) - (points[i - 1] ?? 0)
    len += Math.hypot(dx, dy)
  }
  return len
}

export class ChoreographyController {
  private readonly config: ChoreographyConfig
  private readonly createTween: (config: Konva.TweenConfig) => TweenLike
  private readonly blurFilterOverride?: KonvaBlurFilter | undefined
  private readonly active = new Map<string, ActiveEntry>()
  private readonly waitingQueue: PendingEntry[] = []
  private readonly pendingTimers = new Map<string, PendingEntry>()
  private totalScheduled = 0
  private cancelledCount = 0

  constructor(options: ChoreographyControllerOptions = {}) {
    this.config = mergeConfig(options.config)
    this.createTween = options.tweenFactory ?? defaultTweenFactory
    this.blurFilterOverride = options.blurFilter
  }

  private getBlurFilter(): KonvaBlurFilter | null {
    return this.blurFilterOverride ?? registeredKonvaRuntime?.Blur ?? null
  }

  getStats(): ChoreographyStats {
    return {
      activeCount: this.active.size,
      queuedCount: this.waitingQueue.length,
      totalScheduled: this.totalScheduled,
      cancelledCount: this.cancelledCount,
    }
  }

  private entryKey(slideKey: string, nodeId: string): string {
    return `${slideKey}::${nodeId}`
  }

  private pumpQueue(): void {
    while (this.active.size < this.config.maxConcurrentTweens && this.waitingQueue.length > 0) {
      const next = this.waitingQueue.shift()
      if (!next) break
      next.start()
    }
  }

  scheduleEntrance(
    slideKey: string,
    targets: readonly EntranceTargetInput[],
    options: { reducedMotion?: boolean; slideSize?: ChoreographySlideSize } = {},
  ): void {
    if (targets.length === 0) return
    const reduced = options.reducedMotion ?? isReducedMotionPreferred()
    const plan = computeChoreographyPlan(
      targets.map((t) => t.renderNode),
      {
        reducedMotion: reduced,
        config: this.config,
        ...(options.slideSize ? { slideSize: options.slideSize } : {}),
      },
    )
    const targetById = new Map(targets.map((t) => [t.renderNode.id, t]))
    const layersToRedraw = new Set<Konva.Layer>()

    for (const item of plan) {
      const target = targetById.get(item.node.id)
      if (!target) continue
      const { group, renderNode } = target
      const key = this.entryKey(slideKey, renderNode.id)
      this.cancelNodeInternal(key, true)

      const layer = group.getLayer() ?? null
      if (layer) layersToRedraw.add(layer)

      const prepared = this.prepareAnimation(key, slideKey, item, group, renderNode, reduced)
      this.totalScheduled += 1

      if (reduced) {
        prepared.restore(true)
        continue
      }

      group.opacity(0)

      const pending: PendingEntry = {
        key,
        slideKey,
        nodeId: renderNode.id,
        restore: prepared.restore,
        layer,
        timerId: null,
        start: () => {
          this.pendingTimers.delete(key)
          if (this.active.size >= this.config.maxConcurrentTweens) {
            this.waitingQueue.push(pending)
            return
          }
          const tweens = prepared.launch(() => {
            this.active.delete(key)
            prepared.restore(false)
            layer?.batchDraw()
            this.pumpQueue()
          })
          this.active.set(key, {
            key,
            slideKey,
            nodeId: renderNode.id,
            tweens,
            restore: () => prepared.restore(true),
            layer,
          })
          for (const tw of tweens) tw.play()
        },
      }

      if (item.delayMs <= 0) {
        pending.start()
      } else {
        this.pendingTimers.set(key, pending)
        pending.timerId = setTimeout(() => {
          pending.timerId = null
          pending.start()
        }, item.delayMs)
      }
    }

    for (const l of layersToRedraw) {
      l.batchDraw()
    }
  }

  private cancelNodeInternal(key: string, restoreFinalState: boolean): boolean {
    let touched = false
    const pending = this.pendingTimers.get(key)
    if (pending) {
      if (pending.timerId !== null) clearTimeout(pending.timerId)
      this.pendingTimers.delete(key)
      if (restoreFinalState) pending.restore()
      pending.layer?.batchDraw()
      touched = true
    }

    for (let i = this.waitingQueue.length - 1; i >= 0; i -= 1) {
      const q = this.waitingQueue[i]!
      if (q.key === key) {
        this.waitingQueue.splice(i, 1)
        if (restoreFinalState) q.restore()
        q.layer?.batchDraw()
        touched = true
      }
    }

    const activeEntry = this.active.get(key)
    if (activeEntry) {
      this.active.delete(key)
      for (const tw of activeEntry.tweens) {
        try {
          tw.destroy()
        } catch {

        }
      }
      if (restoreFinalState) activeEntry.restore()
      activeEntry.layer?.batchDraw()
      touched = true
    }

    if (touched) this.cancelledCount += 1
    return touched
  }

  cancelChoreographyForNode(slideKey: string, nodeId: string, restoreFinalState = true): void {
    const key = this.entryKey(slideKey, nodeId)
    if (this.cancelNodeInternal(key, restoreFinalState)) {
      this.pumpQueue()
    }
  }

  cancelChoreographyForSlide(slideKey: string, restoreFinalState = true): void {
    const keys = new Set<string>()
    for (const entry of this.pendingTimers.values()) {
      if (entry.slideKey === slideKey) keys.add(entry.key)
    }
    for (const entry of this.waitingQueue) {
      if (entry.slideKey === slideKey) keys.add(entry.key)
    }
    for (const entry of this.active.values()) {
      if (entry.slideKey === slideKey) keys.add(entry.key)
    }
    for (const key of keys) {
      this.cancelNodeInternal(key, restoreFinalState)
    }
    this.pumpQueue()
  }

  cancelChoreographyForAll(restoreFinalState = true): void {
    const keys = new Set<string>([
      ...this.pendingTimers.keys(),
      ...this.waitingQueue.map((e) => e.key),
      ...this.active.keys(),
    ])
    for (const key of keys) {
      this.cancelNodeInternal(key, restoreFinalState)
    }
  }

  private prepareAnimation(
    _key: string,
    _slideKey: string,
    item: ChoreographyPlanItem,
    group: Konva.Group,
    renderNode: RenderNode,
    reducedMotion: boolean,
  ): {
    launch: (onAllDone: () => void) => TweenLike[]
    restore: (forced?: boolean) => void
  } {
    const { box } = renderNode
    const targetScaleX = box.flipH ? -1 : 1
    const targetScaleY = box.flipV ? -1 : 1
    const targetX = box.x + box.w / 2
    const targetY = box.y + box.h / 2
    const durationSec = Math.max(0.06, item.durationMs / 1000)
    const childRestores: Array<() => void> = []
    let hasClipOverride = false
    let finished = false

    const restore = (forced = false) => {
      if (finished && !forced) return
      finished = true
      group.opacity(1)
      group.x(targetX)
      group.y(targetY)
      group.scaleX(targetScaleX)
      group.scaleY(targetScaleY)
      if (hasClipOverride && typeof group.clip === 'function') {
        try {
          group.clip(undefined as unknown as { x: number; y: number; width: number; height: number })
        } catch {

        }
      }
      for (const fn of childRestores) {
        try {
          fn()
        } catch {

        }
      }
    }

    if (reducedMotion) {
      return {
        restore,
        launch: (onAllDone) => {
          group.opacity(0)
          group.x(targetX)
          group.y(targetY)
          group.scaleX(targetScaleX)
          group.scaleY(targetScaleY)
          const tw = this.createTween({
            node: group,
            opacity: 1,
            duration: durationSec,
            easing: EASINGS.Linear,
            onFinish: onAllDone,
          })
          return [tw]
        },
      }
    }

    const role = item.role

    if (role === 'background') {
      return {
        restore,
        launch: (onAllDone) => {
          const initScale = this.config.backgroundInitialScale
          group.opacity(0)
          group.x(targetX)
          group.y(targetY)
          group.scaleX(targetScaleX * initScale)
          group.scaleY(targetScaleY * initScale)

          const tweens: TweenLike[] = []
          const blurFilter = this.config.backgroundInitialBlurRadius > 0 ? this.getBlurFilter() : null
          const imgChildren = blurFilter ? this.findBlurEligibleImages(group) : []
          for (const imgNode of imgChildren) {
            try {
              const prevFilters = imgNode.filters() ?? []
              const prevBlur = typeof imgNode.blurRadius === 'function' ? imgNode.blurRadius() : 0
              imgNode.cache()
              imgNode.filters([blurFilter!])
              imgNode.blurRadius(this.config.backgroundInitialBlurRadius)
              childRestores.push(() => {
                imgNode.blurRadius(prevBlur)
                imgNode.filters(prevFilters)
                imgNode.clearCache()
              })
              tweens.push(
                this.createTween({
                  node: imgNode,
                  blurRadius: prevBlur,
                  duration: durationSec,
                  easing: EASINGS.EaseOut,
                }),
              )
            } catch {

            }
          }

          tweens.push(
            this.createTween({
              node: group,
              opacity: 1,
              scaleX: targetScaleX,
              scaleY: targetScaleY,
              duration: durationSec,
              easing: EASINGS.EaseOut,
              onFinish: onAllDone,
            }),
          )
          return tweens
        },
      }
    }

    if (role === 'connector_deco') {
      return {
        restore,
        launch: (onAllDone) => {
          const lineShapes = this.findStrokeDrawTargets(group)
          const tweens: TweenLike[] = []
          if (lineShapes.length > 0) {
            group.opacity(0)
            for (const sh of lineShapes) {
              const origDash = typeof sh.dash === 'function' ? [...(sh.dash() ?? [])] : []
              const origOffset = typeof sh.dashOffset === 'function' ? sh.dashOffset() : 0
              const origDashEnabled =
                typeof sh.dashEnabled === 'function' ? sh.dashEnabled() : undefined
              const rawPts =
                typeof (sh as Konva.Line).points === 'function' ? (sh as Konva.Line).points() : []
              const len = Math.max(
                24,
                rawPts.length >= 4 ? approxPolylineLength(rawPts) : Math.hypot(box.w, box.h),
              )
              if (typeof sh.dash === 'function' && typeof sh.dashOffset === 'function') {
                if (typeof sh.dashEnabled === 'function') sh.dashEnabled(true)
                sh.dash([len, len])
                sh.dashOffset(len)
                childRestores.push(() => {
                  sh.dash(origDash)
                  sh.dashOffset(origOffset)
                  if (origDashEnabled !== undefined && typeof sh.dashEnabled === 'function') {
                    sh.dashEnabled(origDashEnabled)
                  }
                })
                tweens.push(
                  this.createTween({
                    node: sh,
                    dashOffset: 0,
                    duration: durationSec,
                    easing: EASINGS.EaseInOut,
                  }),
                )
              }
            }
            tweens.push(
              this.createTween({
                node: group,
                opacity: 1,
                duration: Math.max(0.08, durationSec * 0.6),
                easing: EASINGS.EaseOut,
                onFinish: onAllDone,
              }),
            )
            return tweens
          }

          group.opacity(0)
          group.scaleX(targetScaleX * 0.85)
          group.scaleY(targetScaleY * 0.85)
          tweens.push(
            this.createTween({
              node: group,
              opacity: 1,
              scaleX: targetScaleX,
              scaleY: targetScaleY,
              duration: durationSec,
              easing: EASINGS.EaseOut,
              onFinish: onAllDone,
            }),
          )
          return tweens
        },
      }
    }

    if (role === 'container') {
      return {
        restore,
        launch: (onAllDone) => {

          const initScale = this.config.containerInitialScale
          group.opacity(0)
          group.x(targetX)
          group.y(targetY + 10)
          group.scaleX(targetScaleX * initScale)
          group.scaleY(targetScaleY * initScale)
          const tweens: TweenLike[] = [
            this.createTween({
              node: group,
              opacity: 1,
              y: targetY,
              scaleX: targetScaleX,
              scaleY: targetScaleY,
              duration: durationSec,
              easing: makeOvershootEase(this.config.containerOvershoot),
              onFinish: onAllDone,
            }),
          ]
          return tweens
        },
      }
    }

    if (role === 'image') {
      return {
        restore,
        launch: (onAllDone) => {
          const initScale = this.config.imageInitialScale
          group.opacity(0)
          group.scaleX(targetScaleX * initScale)
          group.scaleY(targetScaleY * initScale)
          const tweens: TweenLike[] = []

          const blurFilter = this.getBlurFilter()
          const imgChildren = blurFilter ? this.findBlurEligibleImages(group) : []
          for (const imgNode of imgChildren) {
            try {
              const prevFilters = imgNode.filters() ?? []
              const prevBlur = typeof imgNode.blurRadius === 'function' ? imgNode.blurRadius() : 0
              imgNode.cache()
              imgNode.filters([blurFilter!])
              imgNode.blurRadius(this.config.imageInitialBlurRadius)
              childRestores.push(() => {
                imgNode.blurRadius(prevBlur)
                imgNode.filters(prevFilters)
                imgNode.clearCache()
              })
              tweens.push(
                this.createTween({
                  node: imgNode,
                  blurRadius: prevBlur,
                  duration: durationSec,
                  easing: EASINGS.EaseOut,
                }),
              )
            } catch {

            }
          }

          tweens.push(
            this.createTween({
              node: group,
              opacity: 1,
              scaleX: targetScaleX,
              scaleY: targetScaleY,
              duration: durationSec,
              easing: EASINGS.EaseOut,
              onFinish: onAllDone,
            }),
          )
          return tweens
        },
      }
    }

    if (role === 'chart_table') {
      return {
        restore,
        launch: (onAllDone) => {
          const tweens: TweenLike[] = []
          if (renderNode.type === 'table') {
            group.opacity(1)
            const tableNode = renderNode as TableRenderNode
            const rowCount = Math.max(1, tableNode.gridY.length - 1)
            const rowStaggerSec = Math.min(
              this.config.tableRowStaggerMs / 1000,
              (durationSec * 0.55) / Math.max(1, rowCount),
            )
            const children = typeof group.getChildren === 'function' ? group.getChildren() : []
            const rowBuckets = new Map<number, Konva.Node[]>()
            for (const child of children) {
              const cy = typeof child.y === 'function' ? child.y() : 0
              const rowIdx = Math.max(
                0,
                tableNode.gridY.findIndex((gy, idx) => idx > 0 && cy < gy) - 1,
              )
              const bucket = rowBuckets.get(rowIdx) ?? []
              bucket.push(child)
              rowBuckets.set(rowIdx, bucket)
            }

            if (rowBuckets.size > 1) {
              let completed = 0
              const rowEntries = [...rowBuckets.entries()].sort((a, b) => a[0] - b[0])
              for (let idx = 0; idx < rowEntries.length; idx += 1) {
                const [, nodesInRow] = rowEntries[idx]!
                const rowDelaySec = idx * rowStaggerSec
                const rowDurSec = Math.max(0.1, durationSec - rowDelaySec)
                for (let nIdx = 0; nIdx < nodesInRow.length; nIdx += 1) {
                  const child = nodesInRow[nIdx]!
                  const origOpacity = typeof child.opacity === 'function' ? child.opacity() : 1
                  const origY = typeof child.y === 'function' ? child.y() : 0
                  child.opacity(0)
                  child.y(origY + 5)
                  childRestores.push(() => {
                    child.opacity(origOpacity)
                    child.y(origY)
                  })
                  const isLastTrigger = idx === rowEntries.length - 1 && nIdx === 0
                  tweens.push(
                    this.createTween({
                      node: child,
                      opacity: origOpacity,
                      y: origY,
                      duration: rowDurSec,
                      easing: EASINGS.EaseOut,
                      ...(isLastTrigger
                        ? {
                            onFinish: () => {
                              completed += 1
                              if (completed >= 1) onAllDone()
                            },
                          }
                        : {}),
                    }),
                  )
                }
              }
              return tweens
            }
          }

          const chartScale = this.config.chartGrowInitialScaleY
          group.opacity(0)
          group.y(targetY + 12)
          group.scaleX(targetScaleX * chartScale)
          group.scaleY(targetScaleY * chartScale)
          tweens.push(
            this.createTween({
              node: group,
              opacity: 1,
              y: targetY,
              scaleX: targetScaleX,
              scaleY: targetScaleY,
              duration: durationSec,
              easing: EASINGS.EaseOut,
              onFinish: onAllDone,
            }),
          )
          return tweens
        },
      }
    }

    const liftPx = role === 'title' ? this.config.titleLiftPx : this.config.bodyLiftPx
    return {
      restore,
      launch: (onAllDone) => {
        group.opacity(0)
        group.y(targetY + liftPx)
        group.scaleX(targetScaleX)
        group.scaleY(targetScaleY)

        const tweens: TweenLike[] = []
        const textLines = this.groupTextNodesByLine(group)
        if (textLines.length > 1) {
          const lineStepSec = Math.min(
            this.config.bodyLineStaggerMs / 1000,
            (durationSec * 0.45) / textLines.length,
          )
          for (let lineIdx = 0; lineIdx < textLines.length; lineIdx += 1) {
            const lineNodes = textLines[lineIdx]!
            const lineDur = Math.max(0.08, durationSec - lineIdx * lineStepSec * 0.4)
            for (const tn of lineNodes) {
              const origOpacity = typeof tn.opacity === 'function' ? tn.opacity() : 1
              const origY = typeof tn.y === 'function' ? tn.y() : 0
              tn.opacity(0)
              tn.y(origY + 4 + lineIdx * 1.5)
              childRestores.push(() => {
                tn.opacity(origOpacity)
                tn.y(origY)
              })
              tweens.push(
                this.createTween({
                  node: tn,
                  opacity: origOpacity,
                  y: origY,
                  duration: lineDur,
                  easing: EASINGS.EaseOut,
                }),
              )
            }
          }
        }

        tweens.push(
          this.createTween({
            node: group,
            opacity: 1,
            y: targetY,
            duration: durationSec,
            easing: EASINGS.EaseOut,
            onFinish: onAllDone,
          }),
        )
        return tweens
      },
    }
  }

  private findBlurEligibleImages(group: Konva.Group): Konva.Image[] {
    if (typeof group.find !== 'function') return []
    const found = group.find((node: Konva.Node) => {
      const cls = typeof node.getClassName === 'function' ? node.getClassName() : ''
      if (cls !== 'Image') return false
      const imgNode = node as Konva.Image
      const raw = typeof imgNode.image === 'function' ? imgNode.image() : null
      if (!raw) return false
      const w = (raw as { width?: number }).width ?? 0
      const h = (raw as { height?: number }).height ?? 0

      return w > 0 && h > 0 && w <= 1200 && h <= 1200 && imgNode.width() > 1 && imgNode.height() > 1
    })
    return found as Konva.Image[]
  }

  private findStrokeDrawTargets(group: Konva.Group): Konva.Shape[] {
    if (typeof group.find !== 'function') return []
    const found = group.find((node: Konva.Node) => {
      const cls = typeof node.getClassName === 'function' ? node.getClassName() : ''
      return cls === 'Line' || cls === 'Arrow' || cls === 'Path'
    })
    return found as Konva.Shape[]
  }

  private groupTextNodesByLine(group: Konva.Group): Konva.Text[][] {
    if (typeof group.find !== 'function') return []
    const texts = group.find((node: Konva.Node) => {
      const cls = typeof node.getClassName === 'function' ? node.getClassName() : ''
      return cls === 'Text'
    }) as Konva.Text[]
    if (texts.length <= 1) return texts.length ? [texts] : []

    const sorted = [...texts].sort((a, b) => a.y() - b.y())
    const lines: Konva.Text[][] = []
    for (const t of sorted) {
      const lastLine = lines[lines.length - 1]
      if (!lastLine || Math.abs(lastLine[0]!.y() - t.y()) > 4) {
        lines.push([t])
      } else {
        lastLine.push(t)
      }
    }
    return lines
  }
}

export const slideChoreography = new ChoreographyController()
