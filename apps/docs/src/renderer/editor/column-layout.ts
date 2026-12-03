import { Extension } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import { splitFloatStyle } from '../pagination-lines'
import type { ColumnSplitShape, VerticalBlockSpec } from '../pagination-types'
import { TopLevelPositions } from './top-level-pos'
import type { LayoutBatch } from './pagination-gaps'
import { columnDecoration, mapColumnDecorations } from './column-layout-recovery'

const key = new PluginKey<DecorationSet>('columnLayout')

export const ColumnLayoutExtension = Extension.create({
  name: 'columnLayout',

  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set, oldState) {
            const next = tr.getMeta(key) as DecorationSet | undefined
            if (next) return next
            return mapColumnDecorations(set, tr, oldState.doc)
          },
        },
        props: {
          decorations(state) {
            return key.getState(state)
          },
        },
      }),
    ]
  },
})

export interface ColumnBlockSpec {

  el: HTMLElement

  widthPx?: number

  contentWPx?: number

  marginLeftPx?: number
  marginRightPx?: number

  marginTopPx?: number

  gridPitchPt?: number

  charSpacePt?: number
  charSpaceSbPt?: number

  dx: number
  dy: number

  pageDx?: number

  vertical?: VerticalBlockSpec

  split?: ColumnSplitShape

  sectionPageStart?: true
}

const SPLIT_CLASS = 'doc-col-split-float'

function splitFloatEl(style: string): HTMLElement {
  const span = document.createElement('span')
  span.className = SPLIT_CLASS
  span.contentEditable = 'false'
  span.setAttribute('aria-hidden', 'true')
  span.style.cssText = style
  return span
}

const PATCH_PROPS = [
  '--col-w',
  '--col-dx',
  '--col-dy',
  '--page-cx',
  '--doc-content-w',
  '--doc-margin-left',
  '--doc-margin-right',
  '--doc-margin-top',
  '--doc-grid-pitch',
  '--doc-char-space',
  '--doc-char-space-sb',
  '--vert-mb',
]

const PATCH_CLASSES = [
  'doc-col-block',
  'doc-grid-block',
  'doc-grid-nosnap',
  'doc-charspace-block',
  'doc-vert-block',
  'doc-vert-first',
  'doc-vert-tbRl',
  'doc-vert-tbRlV',
  'doc-vert-btLr',
  'doc-sect-page-start',
]

function specClass(spec: ColumnBlockSpec, leading = true): string {
  const varsOnly =
    (spec.gridPitchPt !== undefined ||
      spec.charSpacePt !== undefined ||
      spec.marginTopPx !== undefined ||
      spec.sectionPageStart) &&
    spec.widthPx === undefined &&
    spec.contentWPx === undefined &&
    spec.dx === 0 &&
    spec.dy === 0 &&
    !spec.pageDx
  let cls = varsOnly ? 'doc-grid-block' : 'doc-col-block'
  if (spec.gridPitchPt === 0) cls += ' doc-grid-nosnap'
  if (spec.charSpacePt !== undefined) cls += ' doc-charspace-block'
  if (leading && spec.sectionPageStart) cls += ' doc-sect-page-start'
  if (spec.vertical) {
    cls += ` doc-vert-block doc-vert-${spec.vertical.mode}`
    if (leading && spec.vertical.firstOnPage) cls += ' doc-vert-first'
  }
  return cls
}

export function setColumnLayout(
  view: EditorView,
  specs: ColumnBlockSpec[],
  batch?: LayoutBatch,
): void {
  const decos: Decoration[] = []
  const positions = new TopLevelPositions(view)
  const styleOf = new Map<HTMLElement, { style: string; cls: string }>()
  const splitOf = new Map<HTMLElement, string>()
  for (const spec of specs) {
    if (spec.split)
      splitOf.set(
        spec.el,
        splitFloatStyle(
          spec.split.floatPx,
          spec.split.heightPx,
          spec.split.insetPx,
          spec.split.rtl,
        ),
      )
    const style =
      (spec.widthPx !== undefined ? `--col-w:${round2(spec.widthPx)}px;` : '') +
      (spec.contentWPx !== undefined
        ? `--doc-content-w:${round2(spec.contentWPx)}px;--doc-margin-left:${round2(spec.marginLeftPx ?? 0)}px;--doc-margin-right:${round2(spec.marginRightPx ?? 0)}px;`
        : '') +
      (spec.marginTopPx !== undefined ? `--doc-margin-top:${round2(spec.marginTopPx)}px;` : '') +
      (spec.gridPitchPt !== undefined
        ? `--doc-grid-pitch:${spec.gridPitchPt > 0 ? `${round2(spec.gridPitchPt)}pt` : '0.0001px'};`
        : '') +
      (spec.charSpacePt !== undefined ? `--doc-char-space:${round4(spec.charSpacePt)}pt;` : '') +
      (spec.charSpaceSbPt !== undefined
        ? `--doc-char-space-sb:${round4(spec.charSpaceSbPt)}pt;`
        : '') +
      (spec.pageDx ? `--page-cx:${round2(spec.pageDx)}px;` : '') +
      (spec.vertical ? `--vert-mb:${round2(spec.vertical.marginBottomPx)}px;` : '') +
      `--col-dx:${round2(spec.dx)}px;--col-dy:${round2(spec.dy)}px`
    const cls = specClass(spec)
    styleOf.set(spec.el, { style, cls })
    const range = positions.of(spec.el)
    if (!range) continue
    const { from, to } = range

    const continuation =
      spec.vertical || spec.split ? undefined : { class: specClass(spec, false), style }
    decos.push(columnDecoration(from, to, { class: cls, style }, continuation))
    const split = splitOf.get(spec.el)
    if (split)
      decos.push(
        Decoration.widget(from + 1, () => splitFloatEl(split), {
          side: -1,
          key: `col-split-${split}`,
          ignoreSelection: true,
        }),
      )
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = key.getState(view.state)
  if (!prev || !sameCols(prev, next)) {
    if (batch) batch.set(key, next)
    else view.dispatch(view.state.tr.setMeta(key, next).setMeta('addToHistory', false))
  }
  if (batch) batch.then(() => patchNodeViews(view, styleOf, splitOf))
  else patchNodeViews(view, styleOf, splitOf)
}

function patchNodeViews(
  view: EditorView,
  styleOf: Map<HTMLElement, { style: string; cls: string }>,
  splitOf: Map<HTMLElement, string>,
): void {
  const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
  obs?.stop()
  try {
    for (const el of Array.from(
      view.dom.querySelectorAll<HTMLElement>('[data-col-patch]'),
    ) as HTMLElement[]) {
      if (styleOf.has(el)) continue
      el.removeAttribute('data-col-patch')
      el.classList.remove(...PATCH_CLASSES)
      for (const p of PATCH_PROPS) el.style.removeProperty(p)
    }

    for (const el of Array.from(
      view.dom.querySelectorAll<HTMLElement>(`[data-col-split-patch] > .${SPLIT_CLASS}`),
    ) as HTMLElement[]) {
      const host = el.parentElement as HTMLElement
      if (splitOf.get(host) === el.style.cssText) continue
      el.remove()
      host.removeAttribute('data-col-split-patch')
    }
    for (const [el, style] of splitOf) {
      if (el.querySelector(`:scope > .${SPLIT_CLASS}`)) continue
      el.setAttribute('data-col-split-patch', '1')
      el.insertBefore(splitFloatEl(style), el.firstChild)
    }
    for (const [el, { style, cls }] of styleOf) {
      const classes = cls.split(' ')
      if (classes.every((c) => el.classList.contains(c)) && !el.hasAttribute('data-col-patch'))
        continue
      el.setAttribute('data-col-patch', '1')
      el.classList.add(...classes)
      const parts = style.split(';')
      for (const p of PATCH_PROPS) el.style.removeProperty(p)
      for (const part of parts) {
        const i = part.indexOf(':')
        if (i > 0) el.style.setProperty(part.slice(0, i), part.slice(i + 1))
      }
    }
  } finally {
    obs?.start()
  }
}

const round2 = (n: number) => Math.round(n * 100) / 100
const round4 = (n: number) => Math.round(n * 10000) / 10000

function sameCols(a: DecorationSet, b: DecorationSet): boolean {
  const fa = a.find()
  const fb = b.find()
  if (fa.length !== fb.length) return false
  const sig = (d: Decoration) => `${d.from}-${d.to}-${(d.spec as { key?: string }).key ?? ''}`
  const sa = fa.map(sig).sort()
  const sb = fb.map(sig).sort()
  return sa.every((s, i) => s === sb[i])
}
