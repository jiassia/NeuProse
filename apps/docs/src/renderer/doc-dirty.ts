import type { DefaultFonts, HeaderFooter, SectionInfo, StyleUpsert } from '@neuprose/docx-engine'

import { EMPTY_PENDING_NUMBERING } from './doc-state'
import type { PendingNumbering } from './doc-state'

export async function runGuardedDocumentAction(
  confirm: () => Promise<boolean>,
  action: () => void | Promise<unknown>,
): Promise<boolean> {
  if (!(await confirm())) return false
  await action()
  return true
}

export async function runGuardedCandidate<T>(
  confirm: () => Promise<boolean>,
  choose: () => Promise<T | null | undefined>,
  commit: (candidate: T) => void | Promise<unknown>,
  needsGuard: (candidate: T) => boolean = () => true,
): Promise<boolean> {
  const candidate = await choose()
  if (candidate == null) return false
  if (needsGuard(candidate) && !(await confirm())) return false
  await commit(candidate)
  return true
}

export interface DocDirtyState {
  dirtyRef: { current: boolean }
  sectionDirty: boolean
  sectionsDirty: readonly number[]
  sections?: readonly SectionInfo[]
  trailingStartType: unknown
  pageColorDirty: boolean
  headerDirty: boolean
  footerDirty: boolean
  hfVariantsDirty: readonly unknown[]
  sectionHfEdits: Record<string, unknown>
  hfLinks: Record<string, unknown>
  pgNumEdit: unknown
  pgNumDirtySections: readonly number[]
  numberingDirty: boolean
  defaultFonts?: DefaultFonts
  styleUpserts: Record<string, unknown>
  titlePgDirty: boolean
  evenOddHfDirty: boolean
  mirrorMarginsDirty: boolean
  trackRevisionsDirty: boolean
  watermarkDirty: boolean
  inksDirty: boolean
  notesDirty: boolean
  sourcesDirty: boolean
  zoteroDocumentDataDirty: boolean
  themeFontsDirty: boolean
  themeColorsDirty: boolean
  commentsDirty: boolean
  protectionDirty: boolean
  writeProtectionDirty: boolean
  removePersonalInfoDirty: boolean
}

export function isDocDirty(s: DocDirtyState): boolean {
  return (
    s.dirtyRef.current ||
    s.sectionDirty ||
    s.sectionsDirty.length > 0 ||
    s.sections?.some(section => section.lineNumberingOverride !== undefined) === true ||
    s.trailingStartType !== null ||
    s.pageColorDirty ||
    s.headerDirty ||
    s.footerDirty ||
    s.hfVariantsDirty.length > 0 ||
    Object.keys(s.sectionHfEdits).length > 0 ||
    Object.keys(s.hfLinks).length > 0 ||
    s.pgNumEdit !== null ||
    s.pgNumDirtySections.length > 0 ||
    s.numberingDirty ||
    Object.keys(s.styleUpserts).length > 0 ||
    s.defaultFonts !== undefined ||
    s.titlePgDirty ||
    s.evenOddHfDirty ||
    s.mirrorMarginsDirty ||
    s.trackRevisionsDirty ||
    s.watermarkDirty ||
    s.inksDirty ||
    s.notesDirty ||
    s.sourcesDirty ||
    s.zoteroDocumentDataDirty ||
    s.themeFontsDirty ||
    s.themeColorsDirty ||
    s.commentsDirty ||
    s.protectionDirty ||
    s.writeProtectionDirty ||
    s.removePersonalInfoDirty
  )
}

export interface CrossDocEditStateSink {
  setSectionsDirty: (value: number[]) => void
  setTrailingStartType: (value: SectionInfo['startType'] | null) => void
  setSectionHfEdits: (value: Record<string, HeaderFooter>) => void
  setHfLinks: (value: Record<string, true>) => void
  setPgNumEdit: (value: { fmt?: string; start?: number } | null) => void
  setPgNumDirtySections: (value: number[]) => void
  setPendingNumbering: (value: PendingNumbering) => void
  setDefaultFonts?: (fonts: DefaultFonts | undefined) => void
  setStyleUpserts: (value: Record<string, StyleUpsert>) => void
}

export function resetCrossDocEditState(sink: CrossDocEditStateSink): void {
  sink.setSectionsDirty([])
  sink.setTrailingStartType(null)
  sink.setSectionHfEdits({})
  sink.setHfLinks({})
  sink.setPgNumEdit(null)
  sink.setPgNumDirtySections([])
  sink.setPendingNumbering(EMPTY_PENDING_NUMBERING)
  sink.setStyleUpserts({})
  sink.setDefaultFonts?.(undefined)
}
