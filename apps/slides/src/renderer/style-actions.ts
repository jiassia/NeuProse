import type { ShapeRenderNode } from '@neuprose/pptx-render'
import { mergeSlideUpdate } from '../shared/slide-update'
import type {
  EditBackgroundOp,
  EditChartOp,
  EditStrokeOp,
  EditTableStyleOp,
  GradientFillSpec,
} from '../shared/ipc'
import type { FontSizeStep } from '@neuprose/pptx-ops/font-size'
import type { ActionCtx } from './action-context'
import { FIT_WIDTH } from './app-constants'
import {
  applySelectionFontFamily,
  applySelectionParagraphFormat,
  resizeSelectionFont,
  restoreEditSelection,
  setSelectionFontSizePt,
} from './TextEditOverlay'
import type { FormatCmd } from './components/Ribbon'
import type { SlideThemePreset } from './themes'
import { t } from './i18n/locale'

export function onFormat(cmd: FormatCmd): void {
  if (cmd === 'fontSizeUp') resizeSelectionFont(1)
  else if (cmd === 'fontSizeDown') resizeSelectionFont(-1)
  else document.execCommand(cmd)
}

export function onFontFamily(ctx: ActionCtx, family: string): void {
  if (ctx.editing || ctx.editingCell) {
    applySelectionFontFamily(family)
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      fontFamily: family,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export function onFontSize(ctx: ActionCtx, pt: number): void {
  if (ctx.editing || ctx.editingCell) {
    setSelectionFontSizePt(pt)
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      fontSizePt: pt,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export function onFontSizeStep(ctx: ActionCtx, step: FontSizeStep): void {
  if (ctx.editing || ctx.editingCell) {
    resizeSelectionFont(step.dir, step.mode)
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      fontSizeStep: step,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export function onAlign(ctx: ActionCtx, align: 'left' | 'center' | 'right' | 'justify'): void {
  if (ctx.editing || ctx.editingCell) {
    document.execCommand(
      align === 'left'
        ? 'justifyLeft'
        : align === 'center'
          ? 'justifyCenter'
          : align === 'right'
            ? 'justifyRight'
            : 'justifyFull',
    )
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementParagraphFormat({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      align,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export function onTextToggle(
  ctx: ActionCtx,
  kind: 'bold' | 'italic' | 'underline' | 'strike',
): void {
  if (!ctx.selectedIds.length) return
  let allOn = true
  for (const id of ctx.selectedIds) {
    const node = ctx.findNodeCtx(id)?.node
    const text =
      node && (node.type === 'text' || node.type === 'shape')
        ? (node as ShapeRenderNode).text
        : undefined
    const runs =
      text?.lines.flatMap((l) => l.runs).filter((r) => !r.isBullet && r.text.trim()) ?? []
    if (!runs.length || runs.some((r) => !r[kind])) allOn = false
  }
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      [kind]: !allOn,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export function onElementTextColor(ctx: ActionCtx, hex: string): void {
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      color: hex,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export interface ParagraphFormatPatch {
  bullet?: 'char' | 'number' | 'blip' | 'none'
  bulletChar?: string
  bulletFont?: string
  numType?: string
  startAt?: number
  bulletImage?: { base64: string; ext: string }
  bulletHangEmu?: number
  bulletSizePct?: number
  bulletColor?: string
  lineSpacingPct?: number
  spaceBeforePt?: number
  spaceAfterPt?: number
  rtl?: boolean
  indentDelta?: 1 | -1
}

const SELECTION_PATCH_KEYS = new Set([
  'bullet',
  'bulletChar',
  'bulletFont',
  'numType',
  'startAt',
  'bulletImage',
  'lineSpacingPct',
  'spaceBeforePt',
  'spaceAfterPt',
  'rtl',
])

export function onParagraphFormat(ctx: ActionCtx, patch: ParagraphFormatPatch): void {

  const selectable = ctx.editing
    ? Object.keys(patch).every((k) => SELECTION_PATCH_KEYS.has(k))
    : ctx.editingCell != null && Object.keys(patch).every((k) => k === 'rtl')
  if (selectable) {
    const active = document.activeElement
    if (!(active instanceof HTMLElement && active.isContentEditable)) restoreEditSelection()
    if (applySelectionParagraphFormat(patch)) return
  }
  if (!ctx.selectedIds.length) return

  if (
    patch.bullet &&
    patch.bullet !== 'none' &&
    !patch.bulletChar &&
    !patch.numType &&
    !patch.bulletImage &&
    ctx.selectedIds.length === 1
  ) {
    const node = ctx.findNodeCtx(ctx.selectedIds[0]!)?.node
    const text =
      node && (node.type === 'text' || node.type === 'shape')
        ? (node as ShapeRenderNode).text
        : undefined
    const bulletRun = text?.lines.flatMap((l) => l.runs).find((r) => r.isBullet)
    const cur = bulletRun
      ? bulletRun.numType
        ? 'number'
        : bulletRun.image
          ? 'blip'
          : 'char'
      : null
    if (cur === patch.bullet) patch = { ...patch, bullet: 'none' }
  }
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementParagraphFormat({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      ...patch,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export async function onFill(
  ctx: ActionCtx,
  sourceId: string,
  fill: string | GradientFillSpec,
): Promise<void> {
  const groupId = ctx.groupIdOf(sourceId)
  const updated = await window.slidesApi.editFill({
    slideIndex: ctx.current,
    sourceId,
    fill,
    ...(groupId ? { groupId } : {}),
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}

export async function onStroke(
  ctx: ActionCtx,
  sourceId: string,
  stroke: EditStrokeOp['stroke'],
): Promise<void> {
  const groupId = ctx.groupIdOf(sourceId)
  const updated = await window.slidesApi.editStroke({
    slideIndex: ctx.current,
    sourceId,
    stroke,
    ...(groupId ? { groupId } : {}),
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}

type DistributiveOmit<T, K extends PropertyKey> = T extends unknown ? Omit<T, K> : never

export async function onBackground(
  ctx: ActionCtx,
  op: DistributiveOmit<EditBackgroundOp, 'fitWidthPx'>,
): Promise<void> {
  if (!ctx.slide) return
  const r = await window.slidesApi.editBackground({
    ...op,
    fitWidthPx: FIT_WIDTH,
  } as EditBackgroundOp)
  if (r) {
    ctx.setSlides((current) => mergeSlideUpdate(current, r))
    ctx.setDirty(true)
    ctx.setStatus(op.slideIndex === -1 ? t('appStatusBgAppliedAll') : '')
  }
}

export async function applyThemePreset(ctx: ActionCtx, preset: SlideThemePreset): Promise<void> {
  if (!ctx.slide) return
  const r = await window.slidesApi.applyTheme({
    name: preset.name,
    colors: preset.colors,
    ...(preset.majorFont ? { majorFont: preset.majorFont } : {}),
    ...(preset.minorFont ? { minorFont: preset.minorFont } : {}),
    fitWidthPx: FIT_WIDTH,
  })
  if (r && !Array.isArray(r)) {
    ctx.setStatus(t('appStatusThemeApplyFailed', { error: r.error }))
    return
  }
  if (r) {
    ctx.setSlides(r)
    ctx.setSelectedIds([])
    ctx.setEditing(null)
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusThemeApplied', { name: preset.name }))
  }
}

export async function onEditTableStyle(
  ctx: ActionCtx,
  op: Omit<EditTableStyleOp, 'slideIndex' | 'sourceId'>,
): Promise<void> {
  if (!ctx.selectedNode || ctx.selectedNode.type !== 'table') return
  const oldId = ctx.selectedNode.sourceId
  const result = await window.slidesApi.editTableStyle({
    ...op,
    slideIndex: ctx.current,
    sourceId: oldId,
  })
  if (result) {
    ctx.applySlide(ctx.current, result.slide)

    if (result.sourceId) {
      ctx.setSelectedIds([result.sourceId])
      if (ctx.editingCell?.sourceId === oldId)
        ctx.setEditingCell({ ...ctx.editingCell, sourceId: result.sourceId })
    }
  }
}

export async function onEditChart(
  ctx: ActionCtx,
  op: Omit<EditChartOp, 'slideIndex' | 'sourceId'>,
  target?: Pick<EditChartOp, 'slideIndex' | 'sourceId'>,
): Promise<void> {
  const chart = target ?? (ctx.selectedNode?.type === 'chart'
    ? { slideIndex: ctx.current, sourceId: ctx.selectedNode.sourceId } : undefined)
  if (!chart || chart.slideIndex !== ctx.current) return
  const result = await window.slidesApi.editChart({
    ...op,
    ...chart,
  })
  if (result) {
    ctx.applySlide(ctx.current, result.slide)

    if (result.sourceId) ctx.setSelectedIds([result.sourceId])
  }
}

export async function openChartDataDialog(ctx: ActionCtx, clickedSourceId?: string): Promise<void> {
  const sourceId = clickedSourceId ?? (ctx.selectedNode?.type === 'chart' ? ctx.selectedNode.sourceId : undefined)
  if (!sourceId) return
  const target = { slideIndex: ctx.current, sourceId }
  const data = await window.slidesApi.getChartData(target.slideIndex, sourceId)
  if (data) {
    ctx.setChartDataDialogInit({ ...data, target })
    ctx.setChartDataDialogOpen(true)
  }
}
