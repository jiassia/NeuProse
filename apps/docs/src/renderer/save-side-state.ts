import type { FileActionContext } from './file-actions'

export const DOCS_AUTHOR_KEYS = [
  'section',
  'sections',
  'trailingStartType',
  'pageColor',
  'header',
  'footer',
  'hfVariants',
  'sectionHfEdits',
  'hfLinks',
  'titlePg',
  'evenOddHf',
  'mirrorMargins',
  'pgNumEdit',
  'pendingNumbering',
  'defaultFonts',
  'styleUpserts',
  'comments',
  'watermark',
  'watermarkStyle',
  'watermarkPicture',
  'inkAnnotations',
  'footnotes',
  'endnotes',
  'sources',
  'zoteroDocumentData',
  'themeFonts',
  'themeColors',
  'trackChanges',
  'protection',
  'writeProtection',
  'removePersonalInfo',
] as const
export const DOCS_DIRTY_KEYS = [
  'sectionDirty',
  'sectionsDirty',
  'pageColorDirty',
  'headerDirty',
  'footerDirty',
  'hfVariantsDirty',
  'titlePgDirty',
  'evenOddHfDirty',
  'mirrorMarginsDirty',
  'pgNumDirtySections',
  'numberingDirty',
  'commentsDirty',
  'watermarkDirty',
  'inksDirty',
  'notesDirty',
  'sourcesDirty',
  'zoteroDocumentDataDirty',
  'themeFontsDirty',
  'themeColorsDirty',
  'trackRevisionsDirty',
  'protectionDirty',
  'writeProtectionDirty',
  'removePersonalInfoDirty',
] as const

// React side stores are replaced on edits. Compare only authored state and dirty
// flags, not the surrounding context (rebuilt for unrelated UI changes).
const SAVE_KEYS = [...DOCS_AUTHOR_KEYS, ...DOCS_DIRTY_KEYS] as const
export function captureSaveSideState(ctx: FileActionContext): () => boolean {
  const snapshot = SAVE_KEYS.map(key => ctx[key])
  return () => {
    const live = ctx.currentSaveContext?.() ?? ctx
    return SAVE_KEYS.every((key, i) => Object.is(live[key], snapshot[i]))
  }
}
