import type { ShapeRenderNode } from '@neuprose/pptx-render'
import type {
  AnimDirection,
  AnimEffectKind,
  AnimTrigger,
  AnimationItem,
  TransitionKind,
} from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { animClassOf, animGalleryItem } from './animation-play'
import { t } from './i18n/locale'

export async function applyTransition(
  ctx: ActionCtx,
  kind: TransitionKind,
  allSlides: boolean,
): Promise<void> {
  const ok = await window.slidesApi.setTransition({
    slideIndex: allSlides ? -1 : ctx.current,
    kind,
  })
  if (ok) {
    ctx.setTransition(kind)
    ctx.setDirty(true)
    ctx.setStatus(allSlides ? t('appStatusTransitionAll') : t('appStatusTransitionSet'))
  }
}

export function animDefaultDur(effect: AnimEffectKind): number {
  return effect === 'appear' || effect === 'disappear' || animClassOf(effect) === 'media'
    ? 0
    : effect === 'spin' || effect === 'grow' || effect === 'bounce' || effect === 'motionPath'
      ? 2000
      : effect === 'pulse' || effect === 'teeter'
        ? 1000
        : 500
}

export function hoverPreviewAnimation(
  ctx: ActionCtx,
  effect: AnimEffectKind,
  motionPath?: string,
): void {
  if (ctx.selectedIds.length === 0) return
  const items: AnimationItem[] = ctx.selectedIds.map((id) => ({
    sourceId: id,
    targetName: '',
    ...animGalleryItem(effect),
    trigger: 'onClick' as AnimTrigger,
    durationMs: animDefaultDur(effect),
    delayMs: 0,
    ...(motionPath ? { motionPath } : {}),
  }))
  ctx.setHoverAnim({ nonce: Date.now(), items })
}

export async function commitAnimations(ctx: ActionCtx, items: AnimationItem[]): Promise<void> {
  const ok = await window.slidesApi.setAnimations({
    slideIndex: ctx.current,
    items: items.map(({ targetName: _t, preset: _p, ...rest }) => rest),
  })
  if (!ok) return
  ctx.setDirty(true)
  ctx.setAnimations(await window.slidesApi.getAnimations(ctx.current))
}

export function paraCountOf(ctx: ActionCtx, id: string): number {
  const node = ctx.findNodeCtx(id)?.node
  const text =
    node && (node.type === 'text' || node.type === 'shape')
      ? (node as ShapeRenderNode).text
      : undefined
  if (!text) return 0
  return text.lines.filter((l) => l.paraStart !== false).length
}

export function applyAnimation(ctx: ActionCtx, effect: AnimEffectKind | 'none'): void {
  if (ctx.selectedIds.length === 0) return
  const sel = new Set(ctx.selectedIds)
  const kept = ctx.animations.filter((a) => !sel.has(a.sourceId))
  const added =
    effect === 'none'
      ? []
      : ctx.selectedIds.flatMap((id) => {
          const base = {
            sourceId: id,
            targetName: '',
            ...animGalleryItem(effect),
            trigger: 'onClick' as AnimTrigger,
            durationMs: animDefaultDur(effect),
            delayMs: 0,
          }
          const n = ctx.animByParagraph ? paraCountOf(ctx, id) : 0
          return n > 1 ? Array.from({ length: n }, (_, i) => ({ ...base, paragraph: i })) : [base]
        })
  ctx.setSelAnim(-1)
  void commitAnimations(ctx, [...kept, ...added])
  ctx.setStatus(effect === 'none' ? t('appStatusAnimRemoved') : t('appStatusAnimSet'))
}

export function addAnimation(ctx: ActionCtx, effect: AnimEffectKind): void {
  if (ctx.selectedIds.length === 0) return
  const added = ctx.selectedIds.flatMap((id) => {
    const base = {
      sourceId: id,
      targetName: '',
      ...animGalleryItem(effect),
      trigger: 'onClick' as AnimTrigger,
      durationMs: animDefaultDur(effect),
      delayMs: 0,
    }
    const n = ctx.animByParagraph ? paraCountOf(ctx, id) : 0
    return n > 1 ? Array.from({ length: n }, (_, i) => ({ ...base, paragraph: i })) : [base]
  })
  void commitAnimations(ctx, [...ctx.animations, ...added])
  ctx.setStatus(t('appStatusAnimAdded'))
}

export function applyMotionPath(ctx: ActionCtx, path: string): void {
  if (ctx.selectedIds.length === 0) return
  const added = ctx.selectedIds.map((id) => ({
    sourceId: id,
    targetName: '',
    effect: 'motionPath' as AnimEffectKind,
    trigger: 'onClick' as AnimTrigger,
    durationMs: animDefaultDur('motionPath'),
    delayMs: 0,
    motionPath: path,
  }))
  void commitAnimations(ctx, [...ctx.animations, ...added])
  ctx.setStatus(t('appStatusMotionPathAdded'))
}

export interface AnimTimingPatch {
  trigger?: AnimTrigger
  durationMs?: number
  delayMs?: number
  direction?: AnimDirection
  effect?: AnimEffectKind
}

export function patchAnimTiming(ctx: ActionCtx, patch: AnimTimingPatch): void {
  if (ctx.timingIdx < 0) return
  const next = ctx.animations.map((a, i) => {
    if (i !== ctx.timingIdx) return a

    const changesEffectOrDir = patch.effect !== undefined || patch.direction !== undefined
    if (!changesEffectOrDir) return { ...a, ...patch }
    const { presetXml: _px, preset: _p, ...base } = a
    const effectFields = patch.effect !== undefined ? animGalleryItem(patch.effect) : {}
    return {
      ...base,
      ...patch,
      ...effectFields,
    }
  })
  void commitAnimations(ctx, next)
}

export function moveAnimation(ctx: ActionCtx, idx: number, dir: -1 | 1): void {
  const j = idx + dir
  if (idx < 0 || j < 0 || idx >= ctx.animations.length || j >= ctx.animations.length) return
  const next = [...ctx.animations]
  ;[next[idx], next[j]] = [next[j]!, next[idx]!]
  if (ctx.selAnim === idx) ctx.setSelAnim(j)
  else if (ctx.selAnim === j) ctx.setSelAnim(idx)
  void commitAnimations(ctx, next)
}

export function deleteAnimation(ctx: ActionCtx, idx: number): void {
  if (idx < 0 || idx >= ctx.animations.length) return
  if (ctx.selAnim === idx) ctx.setSelAnim(-1)
  else if (ctx.selAnim > idx) ctx.setSelAnim(ctx.selAnim - 1)
  void commitAnimations(
    ctx,
    ctx.animations.filter((_, i) => i !== idx),
  )
}
