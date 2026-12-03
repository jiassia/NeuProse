import type {
  HeaderFooter,
  HfImage,
  HfPartInfo,
  HfPictureEdit,
  SectionInfo,
} from '@neuprose/docx-engine'
import { hfFromPart, type HfVariantKey, type HfVariantsState, type HfView } from './doc-state'

export type HfKind = 'header' | 'footer'

export interface HfDocStrips {
  header: HeaderFooter | null
  footer: HeaderFooter | null
  variants: HfVariantsState
}

export interface HfParsedParts {
  headerImages?: HfImage[] | null
  footerImages?: HfImage[] | null
  headerFirst?: { images?: HfImage[] } | null
  footerFirst?: { images?: HfImage[] } | null
  headerEven?: { images?: HfImage[] } | null
  footerEven?: { images?: HfImage[] } | null
  hfParts?: Record<string, HfPartInfo>
}

export interface HfSectionState {
  sections: SectionInfo[]

  edits: Record<string, HeaderFooter>

  links: Record<string, true>
  docStrips?: HfDocStrips | null
  parsed?: HfParsedParts | null
}

export interface HfResolved {
  value: HeaderFooter | null
  images?: HfImage[]

  owner: number
}

export interface HfCommitTarget {

  key: string
  owner: number
}

export function variantKey(kind: HfKind, variant: Exclude<HfView, 'default'>): HfVariantKey {
  return `${kind}${variant === 'first' ? 'First' : 'Even'}`
}

export function editKey(sectionEnd: number, kind: HfKind, variant: HfView): string {
  return variant === 'default' ? `${sectionEnd}:${kind}` : `${sectionEnd}:${kind}:${variant}`
}

export const linkKey = editKey

export function parseEditKey(key: string): {
  sectionEnd: number
  kind: HfKind
  variant: HfView
} {
  const [end, kind, variant] = key.split(':')
  return {
    sectionEnd: Number(end),
    kind: kind as HfKind,
    variant: (variant as HfView) ?? 'default',
  }
}

export const parseLinkKey = parseEditKey

function refOf(sec: SectionInfo | undefined, kind: HfKind, variant: HfView): string | undefined {
  return sec ? (kind === 'header' ? sec.headerRefs : sec.footerRefs)[variant] : undefined
}

function docStrip(strips: HfDocStrips | null | undefined, kind: HfKind, variant: HfView) {
  if (!strips) return null
  return variant === 'default' ? strips[kind] : strips.variants[variantKey(kind, variant)]
}

function docImages(
  parsed: HfParsedParts | null | undefined,
  kind: HfKind,
  variant: HfView,
): HfImage[] | undefined {
  if (!parsed) return undefined
  if (variant === 'default')
    return (kind === 'header' ? parsed.headerImages : parsed.footerImages) ?? undefined
  const part =
    variant === 'first'
      ? kind === 'header'
        ? parsed.headerFirst
        : parsed.footerFirst
      : kind === 'header'
        ? parsed.headerEven
        : parsed.footerEven
  return part?.images ?? undefined
}

function pendingForRef(
  state: HfSectionState,
  kind: HfKind,
  variant: HfView,
  rId: string,
): HeaderFooter | undefined {
  for (const sec of state.sections) {
    if (refOf(sec, kind, variant) !== rId) continue
    if (state.links[linkKey(sec.lastBlockIndex, kind, variant)]) continue
    const edited = state.edits[editKey(sec.lastBlockIndex, kind, variant)]
    if (edited) return edited
  }
  return undefined
}

const editedImagesMemo = new WeakMap<
  NonNullable<HeaderFooter['pictureEdits']>,
  WeakMap<HfImage[], HfImage[]>
>()

export function withHfPictureEdits(
  images: HfImage[] | undefined,
  value: HeaderFooter | null | undefined,
): HfImage[] | undefined {
  const edits = value?.pictureEdits
  if (!images || !edits) return images
  let memo = editedImagesMemo.get(edits)
  if (!memo) editedImagesMemo.set(edits, (memo = new WeakMap()))
  const hit = memo.get(images)
  if (hit) return hit
  const out = images.map((img): HfImage => {
    const edit = img.drawing == null ? undefined : edits[img.drawing]
    if (!edit) return img

    let next: HfImage = { ...img, widthPx: edit.widthPx, heightPx: edit.heightPx }
    if (edit.posXPx != null) {
      const { posH: _h, ...rest } = next
      next = { ...rest, posXPx: edit.posXPx, posHRel: 'page' }
    }
    if (edit.posYPx != null) {
      const { posV: _v, anchorPara: _a, ...rest } = next
      next = { ...rest, posYPx: edit.posYPx, posVRel: 'page' }
    }
    return next
  })
  memo.set(images, out)
  return out
}

export function ownHf(
  state: HfSectionState,
  si: number,
  kind: HfKind,
  variant: HfView,
): { value: HeaderFooter | null; images?: HfImage[] } | undefined {
  const sec = state.sections[si]
  const single = state.sections.length <= 1
  if (!sec && !single) return undefined
  if (sec && state.links[linkKey(sec.lastBlockIndex, kind, variant)]) return undefined
  const rId = refOf(sec, kind, variant)
  const parts = state.parsed?.hfParts
  const images = rId
    ? parts?.[rId]?.images
    : single
      ? docImages(state.parsed, kind, variant)
      : undefined
  const own = sec ? state.edits[editKey(sec.lastBlockIndex, kind, variant)] : undefined
  if (own) return { value: own, images: withHfPictureEdits(images, own) }
  if (rId) {
    const shared = pendingForRef(state, kind, variant, rId)
    return {
      value: shared ?? hfFromPart(parts?.[rId]),
      images: withHfPictureEdits(images, shared),
    }
  }

  return single ? { value: docStrip(state.docStrips, kind, variant), images } : undefined
}

export function resolveHf(
  state: HfSectionState,
  si: number,
  kind: HfKind,
  variant: HfView,
): HfResolved {
  const start = Math.min(si, Math.max(0, state.sections.length - 1))
  for (let j = start; j >= 0; j--) {
    const own = ownHf(state, j, kind, variant)
    if (own) return { ...own, owner: j }
  }
  return { value: null, owner: start }
}

export function hfLinked(
  state: HfSectionState,
  si: number,
  kind: HfKind,
  variant: HfView,
): boolean | null {
  if (si <= 0 || state.sections.length <= 1) return null
  return ownHf(state, si, kind, variant) === undefined
}

export function hfCommitTarget(
  state: HfSectionState,
  si: number,
  kind: HfKind,
  variant: HfView,
  ownerAtOpen?: number,
): HfCommitTarget | null {
  const { owner } = resolveHf(state, si, kind, variant)
  if (ownerAtOpen !== undefined && owner !== ownerAtOpen && owner !== si) return null
  const sec = state.sections[owner]
  if (!sec) return null
  return { key: editKey(sec.lastBlockIndex, kind, variant), owner }
}

export function withHfEdit(
  state: HfSectionState,
  si: number,
  kind: HfKind,
  variant: HfView,
  next: HeaderFooter,
  ownerAtOpen?: number,
): Pick<HfSectionState, 'edits' | 'links'> | null {
  const target = hfCommitTarget(state, si, kind, variant, ownerAtOpen)
  if (!target) return null
  return {
    edits: { ...state.edits, [target.key]: hfTextCommit(state.edits[target.key], next) },
    links: state.links,
  }
}

export function hfTextCommit(prev: HeaderFooter | undefined, next: HeaderFooter): HeaderFooter {
  const { pictureOnly: _textKept, ...rest } = next
  const pictureEdits = prev?.pictureEdits ?? next.pictureEdits
  return pictureEdits ? { ...rest, pictureEdits } : rest
}

export function withHfPictureEdit(
  state: HfSectionState,
  si: number,
  kind: HfKind,
  variant: HfView,
  drawing: number,
  edit: HfPictureEdit,
): Pick<HfSectionState, 'edits' | 'links'> | null {
  const target = hfCommitTarget(state, si, kind, variant)
  if (!target) return null
  const resolved = resolveHf(state, si, kind, variant).value ?? { text: '' }
  const cur =
    state.edits[target.key] ??
    (Object.values(state.edits).includes(resolved) ? resolved : { ...resolved, pictureOnly: true })

  const prev = cur.pictureEdits?.[drawing]
  const merged: HfPictureEdit = { widthPx: edit.widthPx, heightPx: edit.heightPx }
  const x = edit.posXPx ?? prev?.posXPx
  const y = edit.posYPx ?? prev?.posYPx
  if (x != null) merged.posXPx = x
  if (y != null) merged.posYPx = y
  return {
    edits: {
      ...state.edits,
      [target.key]: { ...cur, pictureEdits: { ...cur.pictureEdits, [drawing]: merged } },
    },
    links: state.links,
  }
}

export function withHfLink(
  state: HfSectionState,
  si: number,
  kind: HfKind,
  variant: HfView,
  on: boolean,
): Pick<HfSectionState, 'edits' | 'links'> | null {
  const sec = state.sections[si]
  if (!sec || si === 0) return null
  const key = editKey(sec.lastBlockIndex, kind, variant)
  if (on) {
    const { [key]: _dropped, ...edits } = state.edits
    return { edits, links: { ...state.links, [key]: true } }
  }
  const copy = resolveHf(state, si, kind, variant).value ?? { text: '' }
  const { [key]: _unlinked, ...links } = state.links
  return { edits: { ...state.edits, [key]: copy }, links }
}

export interface HfSaveOptions {
  sectionHf?: Array<{
    lastBlockIndex: number
    kind: HfKind
    variant: Exclude<HfView, 'default'> | 'default'
    hf: HeaderFooter
  }>
  sectionHfUnlink?: Array<{
    lastBlockIndex: number
    kind: HfKind
    variant: Exclude<HfView, 'default'> | 'default'
  }>
  header?: HeaderFooter
  footer?: HeaderFooter
  headerFirst?: HeaderFooter
  footerFirst?: HeaderFooter
  headerEven?: HeaderFooter
  footerEven?: HeaderFooter
}

export function hfSaveOptions(state: HfSectionState): HfSaveOptions {
  const out: HfSaveOptions = {}
  const last = state.sections[state.sections.length - 1]
  const lastEnd = last?.lastBlockIndex
  const sectionHf: NonNullable<HfSaveOptions['sectionHf']> = []
  for (const [key, hf] of Object.entries(state.edits)) {
    const { sectionEnd, kind, variant } = parseEditKey(key)
    if (state.links[key]) continue
    if (sectionEnd === lastEnd) {
      const slot =
        variant === 'default' ? kind : (`${kind}${variant === 'first' ? 'First' : 'Even'}` as const)
      out[slot] = hf
    } else sectionHf.push({ lastBlockIndex: sectionEnd, kind, variant, hf })
  }
  if (sectionHf.length) out.sectionHf = sectionHf
  const unlink = Object.keys(state.links).map((key) => {
    const { sectionEnd, kind, variant } = parseEditKey(key)
    return { lastBlockIndex: sectionEnd, kind, variant }
  })
  if (unlink.length) out.sectionHfUnlink = unlink
  return out
}
