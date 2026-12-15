import JSZip from 'jszip'
import {
  applyRevisionResolutions,
  cleanMoveRangeMarkers,
  resolvePropChangeXml,
} from './revision-xml'
import { REDACT_EL, REDACT_NS, REDACT_PREFIX } from '@neuprose/agent-core/redact-range'
import {
  applyImageWrap,
  generateParagraphXml,
  inlineRunsXml,
  mergePPrFormat,
  splitXmlChildren,
  inlinePictureDrawingXml,
  NEW_PICTURE_TOKEN_PREFIX,
  patchTableCellTexts,
  type CellParaPatch,
} from './generate'
import {
  NOTE_CONTENT_TYPE,
  NOTE_PART_PATH,
  NOTE_REL_TYPE,
  buildNotesXml,
  rootAttributes,
  type NoteKind,
} from './notes'
import {
  INK_MEDIA_PREFIX,
  anchoredInkRunXml,
  injectInkRunsIntoParagraph,
  stripInkRuns,
} from './ink'
import { resolveRelationshipTargetPath } from './parse-package'
import {
  applyRemoveParts,
  planRemoveParts,
  removePartsRefusalMessageFor,
  type RemovePartsOptions,
} from './remove-parts'
import { assertZipWithinLimits, resolveMainDocumentPath, type ParseExtras } from './parse'
import { cleanupDocxOwnedResources, referencedRelationshipIds } from './resource-cleanup'
import { loadDocxZip } from './zip-load'
import {
  BLANK_NUMBERING_XML,
  abstractNumXml,
  customLevelXml,
  mergeLevelXml,
  numPicBulletXml,
  type CustomNumberingLevel,
} from './blank'
import {
  applyLineNumberingOverrides,
  applyPageNumType,
  applySectionSettings,
  applySectionStartType,
  applyTitlePg,
  hfReferenceRId,
  hfReferenceTags,
  hfReferenceType,
  injectIntoSectPr,
} from './section'
import {
  CUSTOM_XML_REL_TYPE,
  buildSourcesItemPropsXml,
  buildSourcesXml,
  findSourcesPart,
} from './sources'
import {
  THEME_CONTENT_TYPE,
  THEME_PART_PATH,
  THEME_REL_TYPE,
  applyThemeColors,
  applyThemeFonts,
  buildThemeXml,
} from './theme'
import { buildChartPartXml, buildChartWorkbookXlsxBase64, CHART_WORKBOOK_REL_TYPE } from './chart'
import type {
  CommentInfo,
  DocProtection,
  WriteProtection,
  GeneratedBlock,
  HeaderFooter,
  HfParagraph,
  Run,
  NewChart,
  NewImage,
  NewInkImage,
  NoteInfo,
  ParsedDoc,
  RevisionInfo,
  SdtShell,
  SectionSettings,
  SourceInfo,
  StyleInfo,
  ThemeColors,
  ThemeFonts,
} from './types'
import { PAGE_MARK, SECTION_PAGES_MARK, TOTAL_PAGES_MARK } from './types'
import { patchParagraphTexts } from './text-patch'
import { balanceFieldChars } from './field-balance'
import {
  builtInHeadingStyleUpsert,
  mergeDefaultFontsXml,
  upsertStyleXml,
  type DefaultFonts,
  type StyleUpsert,
} from './style-upsert'
import {
  WATERMARK_NS,
  isPictureWatermark,
  isWatermarkChild,
  pictureWatermarkParagraphXml,
  readPictureWatermark,
  watermarkParagraphXml,
  type Watermark,
} from './watermark'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'
import {
  buildContentControlXml,
  nextContentControlId,
  type ContentControlSpec,
} from './content-control'
import {
  CUSTOM_PROPERTIES_CONTENT_TYPE,
  CUSTOM_PROPERTIES_PATH,
  CUSTOM_PROPERTIES_REL_TYPE,
  patchZoteroDocumentDataXml,
} from './zotero-doc-props'
import { applyPropertyChanges, type PropertyChanges } from './doc-properties'
import { patchHfPicturesXml } from './run-picture'

const RELATIONSHIP_ID_NUMBER = /\bId\s*=\s*(["'])rId(\d+)\1/g
const RELATIONSHIP_ID = /\bId\s*=\s*(["'])([^"']*)\1/
const RELATIONSHIP_TYPE = /\bType\s*=\s*(["'])([^"']*)\1/
const RELATIONSHIP_TARGET = /\bTarget\s*=\s*(["'])([^"']*)\1/

const RELATIONSHIP_TAG = /<Relationship\b[^>]*\/>/g

const DRAWING_DOCPR_ID = /<wp:docPr\s[^>]*?\bid\s*=\s*(["'])(\d+)\1/g

const BOOKMARK_ID = /<w:bookmark(?:Start|End)\s[^>]*?\bid\s*=\s*(["'])(\d+)\1/g

const DOCPR_ID_BASE = 9000

const SETTINGS_CHILD_ORDER = [
  'writeProtection',
  'view',
  'zoom',
  'removePersonalInformation',
  'removeDateAndTime',
  'doNotDisplayPageBoundaries',
  'displayBackgroundShape',
  'printPostScriptOverText',
  'printFractionalCharacterWidth',
  'printFormsData',
  'embedTrueTypeFonts',
  'embedSystemFonts',
  'saveSubsetFonts',
  'saveFormsData',
  'mirrorMargins',
  'alignBordersAndEdges',
  'bordersDoNotSurroundHeader',
  'bordersDoNotSurroundFooter',
  'gutterAtTop',
  'hideSpellingErrors',
  'hideGrammaticalErrors',
  'activeWritingStyle',
  'proofState',
  'formsDesign',
  'attachedTemplate',
  'linkStyles',
  'stylePaneFormatFilter',
  'stylePaneSortMethod',
  'documentType',
  'mailMerge',
  'revisionView',
  'trackRevisions',
  'doNotTrackMoves',
  'doNotTrackFormatting',
  'documentProtection',
  'autoFormatOverride',
  'styleLockTheme',
  'styleLockQFSet',
  'defaultTabStop',
  'autoHyphenation',
  'consecutiveHyphenLimit',
  'hyphenationZone',
  'doNotHyphenateCaps',
  'showEnvelope',
  'summaryLength',
  'clickAndTypeStyle',
  'defaultTableStyle',
  'evenAndOddHeaders',
  'bookFoldRevPrinting',
  'bookFoldPrinting',
  'bookFoldPrintingSheets',
  'drawingGridHorizontalSpacing',
  'drawingGridVerticalSpacing',
  'displayHorizontalDrawingGridEvery',
  'displayVerticalDrawingGridEvery',
  'doNotUseMarginsForDrawingGridOrigin',
  'drawingGridHorizontalOrigin',
  'drawingGridVerticalOrigin',
  'doNotShadeFormData',
  'noPunctuationKerning',
  'characterSpacingControl',
  'printTwoOnOne',
  'strictFirstAndLastChars',
  'noLineBreaksAfter',
  'noLineBreaksBefore',
  'savePreviewPicture',
  'doNotValidateAgainstSchema',
  'saveInvalidXml',
  'ignoreMixedContent',
  'alwaysShowPlaceholderText',
  'doNotDemarcateInvalidXml',
  'saveXmlDataOnly',
  'useXSLTWhenSaving',
  'saveThroughXslt',
  'showXMLTags',
  'alwaysMergeEmptyNamespace',
  'updateFields',
  'hdrShapeDefaults',
  'footnotePr',
  'endnotePr',
  'compat',
  'docVars',
  'rsids',
  'mathPr',
  'uiCompat97To2003',
  'attachedSchema',
  'themeFontLang',
  'clrSchemeMapping',
  'doNotIncludeSubdocsInStats',
  'doNotAutoCompressPictures',
  'forceUpgrade',
  'captions',
  'readModeInkLockDown',
  'smartTagType',
  'schemaLibrary',
  'shapeDefaults',
  'doNotEmbedSmartTags',
  'decimalSymbol',
  'listSeparator',
] as const

const ELEMENT_LOCAL_NAME = /<(?:[A-Za-z0-9._-]+:)?([A-Za-z0-9._-]+)[\s/>]/g

function settingsChildRank(localName: string): number {
  return (SETTINGS_CHILD_ORDER as readonly string[]).indexOf(localName)
}

function insertSettingsChild(xml: string, localName: string, childXml: string): string {
  const rank = settingsChildRank(localName)
  for (const m of xml.matchAll(ELEMENT_LOCAL_NAME)) {

    if (settingsChildRank(m[1]) > rank) {
      const at = m.index
      return xml.slice(0, at) + childXml + xml.slice(at)
    }
  }

  const close = xml.match(/<\/(?:[A-Za-z0-9._-]+:)?settings>/)
  if (close?.index !== undefined) {
    return xml.slice(0, close.index) + childXml + xml.slice(close.index)
  }
  return xml.replace(/(<([A-Za-z0-9._-]+:)?settings\b[^>]*>)/, `$1${childXml}`)
}

const relTagWithId = (id: string): RegExp =>
  new RegExp(`<Relationship\\s[^>]*\\bId\\s*=\\s*(["'])${id}\\1[^>]*/>`)

const RELATIONSHIP_TAG_MARKER = /<Relationship\s/

const RELATIONSHIP_TAG_ID = /\bId\s*=\s*(["'])(rId\d+)\1/g

const occupiedRelIds = (relsXml: string): Set<string> => {
  const taken = new Set<string>()
  let pos = 0
  while (pos < relsXml.length) {
    const gt = relsXml.indexOf('>', pos)
    if (gt === -1) break

    if (relsXml[gt - 1] === '/') {
      const chunk = relsXml.slice(pos, gt)
      const marker = chunk.search(RELATIONSHIP_TAG_MARKER)
      if (marker !== -1) {
        RELATIONSHIP_TAG_ID.lastIndex = marker
        let m: RegExpExecArray | null
        while ((m = RELATIONSHIP_TAG_ID.exec(chunk)) !== null) taken.add(m[2])
      }
    }
    pos = gt + 1
  }
  return taken
}

export const nextFreeRelId = (relsXml: string): string => {
  const taken = occupiedRelIds(relsXml)
  let n = 1
  while (taken.has(`rId${n}`)) n++
  return `rId${n}`
}

export type ParsedDocFull = ParsedDoc & { extras: ParseExtras }

function saveBlockDocxIndex(fb: SaveBlock): number | undefined {
  if (fb.kind === 'original') return fb.docxIndex
  if (fb.kind === 'generated' || fb.kind === 'xml') return fb.docxIndex
  return undefined
}

export type SaveBlock = (
  | { kind: 'original'; docxIndex: number }
  | { kind: 'generated'; block: GeneratedBlock; docxIndex?: number }

  | {
      kind: 'xml'
      xml: string
      docxIndex?: number
      replaceImage?: { base64: string; mime: NewImage['mime'] }
    }

  | { kind: 'image'; image: NewImage }

  | { kind: 'images'; images: NewImage[] }

  | { kind: 'chart'; chart: NewChart; extentPx?: { w: number; h: number } }
) & {

  revision?: { kind: 'ins' | 'del' } & RevisionInfo
}

export interface SaveOptions {

  savedAt?: string

  contentControls?: {
    wrap?: Array<{ docxIndexes: number[]; spec: ContentControlSpec }>
    unwrap?: Array<{ tag: string }>
  }

  revisionIdFloor?: number

  pageCount?: number

  newPictures?: Record<string, { base64: string; mime: NewImage['mime'] }>

  zoteroDocumentData?: string

  trailingSectPr?: string
  sectionLineNumbering?: Array<string | null | undefined>

  trailingSectPrChange?: 'accept' | 'reject'

  section?: SectionSettings

  sectionStartType?: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn'

  pgNumType?: { fmt?: string; start?: number }

  pageColor?: string | null

  header?: HeaderFooter

  footer?: HeaderFooter

  headerFirst?: HeaderFooter
  footerFirst?: HeaderFooter

  headerEven?: HeaderFooter
  footerEven?: HeaderFooter

  titlePg?: boolean

  sectionHf?: Array<{
    lastBlockIndex: number
    kind: 'header' | 'footer'
    hf: HeaderFooter

    variant?: 'default' | 'first' | 'even'
  }>

  sectionHfUnlink?: Array<{
    lastBlockIndex: number
    kind: 'header' | 'footer'
    variant?: 'default' | 'first' | 'even'
  }>

  evenAndOddHeaders?: boolean

  mirrorMargins?: boolean

  trackRevisions?: boolean

  hfAllSections?: boolean

  numbering?: {

    newDefs?: Array<{ numId: string; kind: 'bullet' | 'ordered'; levels?: CustomNumberingLevel[] }>
    restartNums?: Array<{
      numId: string
      abstractNumId: string
      startOverrides: Record<number, number>
    }>

    levelEdits?: Array<{ abstractNumId: string; ilvl: number; level: CustomNumberingLevel }>

    picBullets?: Array<{ id: number; base64: string; mime: NewImage['mime'] }>
  }

  styleUpserts?: StyleUpsert[]
  defaultFonts?: DefaultFonts

  partXml?: Record<string, string>

  partBinary?: Record<string, string>

  comments?: CommentInfo[]

  protection?: DocProtection | null

  writeProtection?: WriteProtection | null

  removePersonalInfo?: boolean

  footnotes?: NoteInfo[]
  endnotes?: NoteInfo[]

  watermark?: Watermark | null

  inks?: NewInkImage[]

  sources?: SourceInfo[]

  themeFonts?: ThemeFonts

  themeColors?: ThemeColors

  properties?: PropertyChanges

  removeParts?: RemovePartsOptions
}

const HYPERLINK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const HF_REL_TYPE = {
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
} as const
export type { StyleUpsert } from './style-upsert'

const NUMBERING_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'
const COMMENTS_EXT_REL_TYPE =
  'http://schemas.microsoft.com/office/2011/relationships/commentsExtended'
const COMMENTS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
const SETTINGS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings'
const CHART_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const XLSX_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

function replaceAbstractNumLevel(
  xml: string,
  abstractNumId: string,
  ilvl: number,
  level: CustomNumberingLevel,
): string {
  const absRe = new RegExp(
    `<w:abstractNum [^>]*w:abstractNumId="${abstractNumId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*>[\\s\\S]*?</w:abstractNum>`,
  )
  const abs = absRe.exec(xml)
  if (!abs) return xml
  const lvlRe = new RegExp(
    `<w:lvl [^>]*w:ilvl="${ilvl}"[^>]*>[\\s\\S]*?</w:lvl>|<w:lvl [^>]*w:ilvl="${ilvl}"[^>]*/>`,
  )
  let body = abs[0]
  const existing = lvlRe.exec(body)?.[0]
  if (existing) body = body.replace(existing, mergeLevelXml(existing, level, ilvl))
  else {
    const lvlXml = customLevelXml(level, ilvl)
    const later = new RegExp(`<w:lvl [^>]*w:ilvl="(\\d)"`, 'g')
    let insertAt = body.lastIndexOf('</w:abstractNum>')
    for (const m of body.matchAll(later)) {
      if (parseInt(m[1], 10) > ilvl) {
        insertAt = m.index!
        break
      }
    }
    body = body.slice(0, insertAt) + lvlXml + body.slice(insertAt)
  }
  return xml.replace(abs[0], body)
}

const IMAGE_EXT: Record<NewImage['mime'], string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
}

export async function findChartWorkbookPath(
  docxBytes: Uint8Array,
  chartPath: string,
): Promise<string | null> {
  try {
    const zip = await loadDocxZip(docxBytes)

    const dir = chartPath.substring(0, chartPath.lastIndexOf('/'))
    const file = chartPath.substring(chartPath.lastIndexOf('/') + 1)
    const relsPath = `${dir}/_rels/${file}.rels`
    const relsFile = zip.file(relsPath)
    if (!relsFile) return null
    const relsXml = await relsFile.async('text')

    for (const tag of relsXml.match(RELATIONSHIP_TAG) ?? []) {
      const type = RELATIONSHIP_TYPE.exec(tag)?.[2]
      if (!type?.endsWith('/package')) continue
      const target = RELATIONSHIP_TARGET.exec(tag)?.[2]
      if (target) return resolveRelationshipTargetPath(chartPath, target)
    }
    return null
  } catch {
    return null
  }
}

export async function readDocxPartBase64(
  docxBytes: Uint8Array,
  path: string,
): Promise<string | null> {
  try {
    const zip = await loadDocxZip(docxBytes)
    const file = zip.file(path)
    if (!file) return null
    const bytes = await file.async('uint8array')
    let binary = ''
    for (let i = 0; i < bytes.length; i++) binary += String.fromCharCode(bytes[i])
    return btoa(binary)
  } catch {
    return null
  }
}

const CORE_PROPS_PATH = 'docProps/core.xml'

function patchCoreProps(xml: string, savedAt?: string): string | null {
  const iso = (savedAt ?? new Date().toISOString()).replace(/\.\d{3}Z$/, 'Z')
  let out = xml.replace(/(<dcterms:modified[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${iso}$2`)
  out = out.replace(/(<cp:revision>)(\d+)(<\/cp:revision>)/, (_m, open, n, close) => {
    const next = parseInt(n, 10) + 1
    return Number.isFinite(next) ? `${open}${next}${close}` : `${open}${n}${close}`
  })
  return out === xml ? null : out
}

function defaultParagraphStyleId(styles: ReadonlyMap<string, StyleInfo>): string | undefined {
  for (const info of styles.values())
    if (info.type === 'paragraph' && info.isDefault) return info.styleId
  return undefined
}

export function missingHeadingLevels(
  blocks: readonly SaveBlock[],
  headingStyleIds: ReadonlyMap<number, string>,
): number[] {
  const missing = new Set<number>()
  for (const fb of blocks) {
    if (fb.kind !== 'generated') continue
    const { block } = fb
    if (block.type !== 'heading' || block.outlineOnly || block.styleId) continue
    const level = Math.min(Math.max(block.level ?? 1, 1), 9)
    if (!headingStyleIds.has(level)) missing.add(level)
  }
  return [...missing].sort((a, b) => a - b)
}

export async function saveDocx(
  parsed: ParsedDocFull,
  finalBlocks: SaveBlock[],
  options: SaveOptions = {},
): Promise<Uint8Array> {
  const { documentXml, originalBytes, bodyContentStart, bodyContentEnd } = parsed.internal
  const { elements, opaqueRegions } = parsed.extras
  const scrubPersonalInfo = options.removePersonalInfo ?? parsed.removePersonalInfo ?? false

  const visibleOriginalOrder = parsed.blocks.filter((b) => !b.hidden).map((b) => b.docxIndex)
  const isUnchanged =
    finalBlocks.length === visibleOriginalOrder.length &&
    finalBlocks.every(
      (fb, i) =>
        fb.kind === 'original' &&
        fb.docxIndex === visibleOriginalOrder[i] &&
        fb.revision === undefined,
    ) &&
    options.section === undefined &&
    options.trailingSectPr === undefined &&
    options.trailingSectPrChange === undefined &&
    options.sectionLineNumbering === undefined &&
    options.zoteroDocumentData === undefined &&
    options.sectionStartType === undefined &&
    options.pgNumType === undefined &&
    options.pageColor === undefined &&
    options.header === undefined &&
    options.footer === undefined &&
    options.headerFirst === undefined &&
    options.footerFirst === undefined &&
    options.headerEven === undefined &&
    options.footerEven === undefined &&
    options.titlePg === undefined &&
    (options.sectionHf === undefined || options.sectionHf.length === 0) &&
    (options.sectionHfUnlink === undefined || options.sectionHfUnlink.length === 0) &&
    options.numbering === undefined &&
    options.defaultFonts === undefined &&
    (options.styleUpserts === undefined || options.styleUpserts.length === 0) &&
    options.evenAndOddHeaders === undefined &&
    options.mirrorMargins === undefined &&
    options.trackRevisions === undefined &&
    options.comments === undefined &&
    options.protection === undefined &&
    options.writeProtection === undefined &&
    options.removePersonalInfo === undefined &&
    options.footnotes === undefined &&
    options.endnotes === undefined &&
    options.watermark === undefined &&
    options.inks === undefined &&
    options.sources === undefined &&
    options.themeFonts === undefined &&
    options.themeColors === undefined &&
    options.properties === undefined &&
    options.contentControls === undefined &&
    (options.partXml === undefined || Object.keys(options.partXml).length === 0) &&
    (options.partBinary === undefined || Object.keys(options.partBinary).length === 0)
  if (isUnchanged && !scrubPersonalInfo) {

    if (options.removeParts === undefined) {

      if (cleanMoveRangeMarkers(documentXml).removed === 0) return originalBytes
    } else {
      const plan = await planRemoveParts(originalBytes, options.removeParts)

      if (plan.refusedPaths.length > 0)
        throw new Error(removePartsRefusalMessageFor(plan.refusedPaths))
      if (plan.removedPaths.length === 0) return originalBytes
    }
  }

  const zip = await loadDocxZip(originalBytes)
  assertZipWithinLimits(zip)
  const docPath = (await resolveMainDocumentPath(zip)) ?? 'word/document.xml'

  const customPropertiesEntry = zip.file(CUSTOM_PROPERTIES_PATH)
  const shouldWriteZoteroData =
    options.zoteroDocumentData !== undefined &&
    (options.zoteroDocumentData !== '' || customPropertiesEntry !== null)
  const customPropertiesXml = shouldWriteZoteroData
    ? patchZoteroDocumentDataXml(
        customPropertiesEntry ? await customPropertiesEntry.async('string') : null,
        options.zoteroDocumentData!,
      )
    : null
  const customPropertiesIsNew = customPropertiesXml !== null && customPropertiesEntry === null
  const rootRelsPath = '_rels/.rels'
  let rootRelsXml: string | null = null
  if (customPropertiesIsNew) {
    const rootRelsEntry = zip.file(rootRelsPath)
    if (rootRelsEntry) {
      rootRelsXml = await rootRelsEntry.async('string')
      if (!rootRelsXml.includes(CUSTOM_PROPERTIES_REL_TYPE)) {
        const rId = `rId${maxRelId(rootRelsXml) + 1}`
        rootRelsXml = rootRelsXml.replace(
          '</Relationships>',
          `<Relationship Id="${rId}" Type="${CUSTOM_PROPERTIES_REL_TYPE}" Target="${CUSTOM_PROPERTIES_PATH}"/></Relationships>`,
        )
      }
    }
  }

  const relsPath = docPath.replace(/([^/]+)$/, '_rels/$1.rels')
  const relsFile = zip.file(relsPath)

  let relsXml = relsFile
    ? await relsFile.async('string')
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const newRels: Array<{ rId: string; type: string; target: string; external: boolean }> = []
  let nextRelNum = maxRelId(relsXml) + 1
  const allocateHyperlinkRel = (href: string): string => {
    const existing = newRels.find((r) => r.external && r.target === href)
    if (existing) return existing.rId
    const rId = `rId${nextRelNum++}`
    newRels.push({ rId, type: HYPERLINK_REL_TYPE, target: href, external: true })
    return rId
  }

  const headingStyleIds = new Map(parsed.headingStyleIds)
  const headingUpserts: StyleUpsert[] = []
  for (const level of missingHeadingLevels(finalBlocks, headingStyleIds)) {
    const up = builtInHeadingStyleUpsert(level, defaultParagraphStyleId(parsed.styles))
    headingUpserts.push(up)
    headingStyleIds.set(level, up.styleId)
  }
  const styleUpserts = [...(options.styleUpserts ?? []), ...headingUpserts]

  const genCtx = {
    headingStyleIds,
    listParagraphStyleId: parsed.listParagraphStyleId,
    allocateHyperlinkRel,
    allocateBookmarkId: nextBookmarkIdAllocator(documentXml),
    allocateRevisionId: nextRevisionIdAllocator(
      [documentXml, ...(await storyPartsXml(zip))],
      options.revisionIdFloor,
    ),
  }

  const newMedia: Array<{ path: string; base64: string }> = []
  const usedExtensions = new Set<string>()

  const mediaRelByContent = new Map<string, string>()
  const mediaPathByContent = new Map<string, string>()
  let imageSeq = nextImageSeq(zip)

  let docPrSeq = nextDocPrSeq(zip, documentXml)

  const landMedia = (image: {
    base64: string
    mime: NewImage['mime']
    sourcePart?: string
  }): string => {
    if (image.sourcePart) return image.sourcePart
    const contentKey = `${image.mime}:${image.base64}`
    let mediaPath = mediaPathByContent.get(contentKey)
    if (mediaPath === undefined) {
      const ext = IMAGE_EXT[image.mime]
      mediaPath = `word/media/aidocs${imageSeq++}.${ext}`
      newMedia.push({ path: mediaPath, base64: image.base64 })
      usedExtensions.add(ext)
      mediaPathByContent.set(contentKey, mediaPath)
    }
    return mediaPath
  }

  const embedImageMedia = (image: {
    base64: string
    mime: NewImage['mime']
    sourcePart?: string
  }): string => {
    const contentKey = image.sourcePart
      ? `part:${image.sourcePart}`
      : `${image.mime}:${image.base64}`
    let rId = mediaRelByContent.get(contentKey)
    if (rId === undefined) {
      const mediaPath = landMedia(image)
      rId = `rId${nextRelNum++}`
      newRels.push({
        rId,
        type: IMAGE_REL_TYPE,
        target: mediaPath.replace(/^word\//, ''),
        external: false,
      })
      mediaRelByContent.set(contentKey, rId)
    }
    return rId
  }
  const embedImage = (image: NewImage): string => {
    const rId = embedImageMedia(image)

    const docPrId = DOCPR_ID_BASE + ++docPrSeq
    const ps = image.paraSpacing
    const spacingAttrs: string[] = []
    if (ps?.beforeTwips && ps.beforeTwips > 0)
      spacingAttrs.push(`w:before="${Math.round(ps.beforeTwips)}"`)
    if (ps?.afterTwips !== undefined && ps.afterTwips >= 0)
      spacingAttrs.push(`w:after="${Math.round(ps.afterTwips)}"`)
    if (ps?.lineTwips && ps.lineRule)
      spacingAttrs.push(`w:line="${Math.round(ps.lineTwips)}"`, `w:lineRule="${ps.lineRule}"`)

    const spacing = spacingAttrs.length > 0 ? `<w:spacing ${spacingAttrs.join(' ')}/>` : ''
    const jc = image.align && image.align !== 'left' ? `<w:jc w:val="${image.align}"/>` : ''
    const pPr = spacing || jc ? `<w:pPr>${spacing}${jc}</w:pPr>` : ''
    const drawing = inlinePictureDrawingXml({ ...image, rId, docPrId })
    const xml = `<w:p>${pPr}<w:r>${drawing}</w:r></w:p>`

    const marginAlign =
      image.posOffsetEmu === undefined && image.posH && image.posV
        ? { h: image.posH, v: image.posV }
        : undefined
    return image.wrap
      ? applyImageWrap(xml, image.wrap, image.posOffsetEmu, marginAlign, image.zOrder)
      : xml
  }

  const resolveNewPictures = (xml: string): string => {
    const pictures = options.newPictures
    if (!pictures || !xml.includes(NEW_PICTURE_TOKEN_PREFIX)) return xml
    const docPrIdOf = (token: string): number => {
      let id = newPictureDocPrIds.get(token)
      if (id === undefined) {
        id = DOCPR_ID_BASE + ++docPrSeq
        newPictureDocPrIds.set(token, id)
      }
      return id
    }
    return xml.replace(
      new RegExp(`(r:embed|id|name)="(Picture )?(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)"`, 'g'),
      (whole, attr: string, prefix: string | undefined, token: string) => {
        const picture = pictures[token]
        if (!picture) return whole
        if (attr === 'r:embed') return `r:embed="${embedImageMedia(picture)}"`
        return `${attr}="${prefix ?? ''}${docPrIdOf(token)}"`
      },
    )
  }
  const newPictureDocPrIds = new Map<string, number>()

  const embedImages = (images: NewImage[]): string => {
    const paras = images.map(embedImage)
    if (paras.length <= 1) return paras[0] ?? ''
    const runOf = (para: string) => para.slice(para.indexOf('<w:r>'), para.lastIndexOf('</w:p>'))
    const first = paras[0]
    return (
      first.slice(0, first.lastIndexOf('</w:p>')) + paras.slice(1).map(runOf).join('') + '</w:p>'
    )
  }

  const newChartParts: Array<{ path: string; xml: string }> = []
  const newChartWorkbooks: Array<{
    xlsxPath: string
    relsPath: string
    relsXml: string
    base64: string
  }> = []
  const embedChart = async (
    chart: NewChart,
    extentPx?: { w: number; h: number },
  ): Promise<string> => {
    let n = 1
    while (
      zip.file(`word/charts/chart${n}.xml`) ||
      newChartParts.some((p) => p.path === `word/charts/chart${n}.xml`)
    ) {
      n++
    }
    const path = `word/charts/chart${n}.xml`
    const rId = `rId${nextRelNum++}`
    newRels.push({ rId, type: CHART_REL_TYPE, target: `charts/chart${n}.xml`, external: false })

    const wbBase64 = await buildChartWorkbookXlsxBase64(chart.categories, chart.series)
    const xlsxPath = `word/charts/embeddings/workbook${n}.xlsx`
    const wbRId = 'rId1'
    const chartRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="${wbRId}" Type="${CHART_WORKBOOK_REL_TYPE}" Target="embeddings/workbook${n}.xlsx"/>` +
      '</Relationships>'
    newChartParts.push({ path, xml: buildChartPartXml(chart, wbRId) })
    newChartWorkbooks.push({
      xlsxPath,
      relsPath: `word/charts/_rels/chart${n}.xml.rels`,
      relsXml: chartRelsXml,
      base64: wbBase64,
    })

    const docPrId = DOCPR_ID_BASE + ++docPrSeq
    const cx = extentPx ? Math.max(1, Math.round(extentPx.w * 9525)) : 5486400
    const cy = extentPx ? Math.max(1, Math.round(extentPx.h * 9525)) : 3200400
    return (
      '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:docPr id="${docPrId}" name="Chart ${docPrId}"/>` +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rId}"/>` +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    )
  }

  const inksByBlock = new Map<number, NewInkImage[]>()
  for (const ink of options.inks ?? []) {
    const list = inksByBlock.get(ink.blockIndex)
    if (list) list.push(ink)
    else inksByBlock.set(ink.blockIndex, [ink])
  }

  let inkSeq = 1

  const inkRunXml = (ink: NewInkImage): string => {
    const mediaPath = `word/media/${INK_MEDIA_PREFIX}${inkSeq++}.png`
    const rId = `rId${nextRelNum++}`
    newRels.push({
      rId,
      type: IMAGE_REL_TYPE,
      target: mediaPath.replace(/^word\//, ''),
      external: false,
    })
    newMedia.push({ path: mediaPath, base64: ink.base64 })
    usedExtensions.add('png')
    return anchoredInkRunXml(ink, rId, 9000 + inkSeq)
  }

  const sectBlock = parsed.blocks.find((b) => b.hidden && b.originalXml?.includes('<w:sectPr'))
  const trailingSectPr = sectBlock?.originalXml ?? ''
  const relTargets = new Map<string, string>()
  if (relsXml) {
    for (const tag of relsXml.match(RELATIONSHIP_TAG) ?? []) {
      const id = RELATIONSHIP_ID.exec(tag)?.[2]
      const target = RELATIONSHIP_TARGET.exec(tag)?.[2]
      if (id && target) relTargets.set(id, target)
    }
  }
  const hfParts: Array<{ path: string; xml: string }> = []
  const hfRefTags: string[] = []
  const hfOverrides: string[] = []

  const hfRelsOut = new Map<string, string>()

  const savedSectPr = options.section
    ? applySectionSettings(options.trailingSectPr ?? trailingSectPr, options.section)
    : (options.trailingSectPr ?? trailingSectPr)
  const sectAttr = (tag: RegExp, key: string): number | null => {
    const el = tag.exec(savedSectPr)?.[0]
    const v = el ? new RegExp(`\\sw:${key}="(-?\\d+)"`).exec(el)?.[1] : undefined
    return v ? parseInt(v, 10) : null
  }
  const pgW = sectAttr(/<w:pgSz\b[^>]*>/, 'w')
  const pgH = sectAttr(/<w:pgSz\b[^>]*>/, 'h')
  const marginBoxPt =
    pgW && pgH
      ? {
          widthPt:
            (pgW -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'left') ?? 1440) -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'right') ?? 1440)) /
            20,
          heightPt:
            (pgH -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'top') ?? 1440) -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'bottom') ?? 1440)) /
            20,
        }
      : null

  const watermarkXmlFor = async (
    watermark: Watermark | null | undefined,
    partPath: string,
    originalXml: string | null,
  ): Promise<string | undefined> => {
    if (watermark === undefined) return undefined
    const relsPath = partPath.replace(/^word\/([^/]+)$/, 'word/_rels/$1.rels')
    const relsFile = zip.file(relsPath)
    let relsXml =
      (await relsFile?.async('string')) ??
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    let relsChanged = false
    const old = originalXml ? readPictureWatermark(originalXml) : null
    if (
      old &&
      (originalXml!.match(new RegExp(`r:id\\s*=\\s*(["'])${old.rId}\\1`, 'g')) ?? []).length === 1
    ) {
      const before = relsXml
      relsXml = relsXml.replace(relTagWithId(old.rId), '')
      relsChanged = relsXml !== before
    }
    let xml: string
    if (watermark === null) xml = ''
    else if (!isPictureWatermark(watermark)) xml = watermarkParagraphXml(watermark)
    else {
      const mediaPath = landMedia(watermark.image)
      const rId = nextFreeRelId(relsXml)
      relsXml = relsXml.replace(
        '</Relationships>',
        `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${mediaPath.replace(/^word\//, '')}"/></Relationships>`,
      )
      relsChanged = true
      xml = pictureWatermarkParagraphXml(watermark, rId, marginBoxPt)
    }
    if (relsChanged) hfRelsOut.set(relsPath, relsXml)
    return xml
  }

  const resolveHfNewPictures = async (partPath: string, xml: string, hf: HeaderFooter) => {
    const pictures = hf.newPictures
    if (!pictures || !xml.includes(NEW_PICTURE_TOKEN_PREFIX)) return xml
    const relsPath = partPath.replace(/^word\/([^/]+)$/, 'word/_rels/$1.rels')
    let relsXml =
      hfRelsOut.get(relsPath) ??
      (await zip.file(relsPath)?.async('string')) ??
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    const rIds = new Map<string, string>()
    const docPrIds = new Map<string, number>()
    const out = xml.replace(
      new RegExp(`(r:embed|id|name)="(Picture )?(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)"`, 'g'),
      (whole, attr: string, prefix: string | undefined, token: string) => {
        const picture = pictures[token]
        if (!picture) return whole
        if (attr === 'r:embed') {
          let rId = rIds.get(token)
          if (rId === undefined) {
            rId = nextFreeRelId(relsXml)
            relsXml = relsXml.replace(
              '</Relationships>',
              `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${landMedia(picture).replace(/^word\//, '')}"/></Relationships>`,
            )
            rIds.set(token, rId)
          }
          return `r:embed="${rId}"`
        }
        let id = docPrIds.get(token)
        if (id === undefined) {
          id = DOCPR_ID_BASE + ++docPrSeq
          docPrIds.set(token, id)
        }
        return `${attr}="${prefix ?? ''}${id}"`
      },
    )
    if (rIds.size > 0) hfRelsOut.set(relsPath, relsXml)
    return out
  }

  const editedHfPartXml = (
    kind: 'header' | 'footer',
    hf: HeaderFooter,
    originalXml: string | null,
  ): string => {
    const base =
      originalXml && hf.pictureEdits
        ? patchHfPicturesXml(originalXml, hf.pictureEdits)
        : originalXml
    if (base && (hf.pictureOnly || hf.keepContent)) return base
    return headerFooterPartXml(kind, hf, undefined, base, options.pageCount)
  }
  const planHeaderFooter = async (
    kind: 'header' | 'footer',
    hf: HeaderFooter | undefined,
    hfType: 'default' | 'first' | 'even' = 'default',
  ) => {
    if (hf === undefined) return
    const refs = hfReferenceTags(trailingSectPr, kind)

    const existing =
      refs.find((r) => hfReferenceType(r) === hfType) ??
      (hfType === 'default'
        ? (refs.find((r) => hfReferenceType(r) === 'odd') ??
          refs.find((r) => hfReferenceType(r) === undefined))
        : undefined)
    const rId = existing ? hfReferenceRId(existing) : undefined
    const target = rId ? relTargets.get(rId) : undefined
    if (target) {
      const path = resolveRelationshipTargetPath(docPath, target)
      if (!path) return
      const file = zip.file(path)
      const originalXml = hfOriginalXml(hf, file ? await file.async('string') : null)
      const partXml = await resolveHfNewPictures(path, editedHfPartXml(kind, hf, originalXml), hf)
      hfParts.push({ path, xml: partXml })
    } else {
      let n = 1
      while (
        zip.file(`word/${kind}${n}.xml`) ||
        hfParts.some((p) => p.path === `word/${kind}${n}.xml`)
      )
        n++
      const filename = `${kind}${n}.xml`
      const partXml = await resolveHfNewPictures(
        `word/${filename}`,
        headerFooterPartXml(kind, hf, undefined, null, options.pageCount),
        hf,
      )
      const newRId = `rId${nextRelNum++}`
      newRels.push({ rId: newRId, type: HF_REL_TYPE[kind], target: filename, external: false })
      hfParts.push({ path: `word/${filename}`, xml: partXml })
      hfRefTags.push(`<w:${kind}Reference w:type="${hfType}" r:id="${newRId}"/>`)
      hfOverrides.push(
        `<Override PartName="/word/${filename}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`,
      )
    }
  }

  await planHeaderFooter('header', options.header)
  await planHeaderFooter('footer', options.footer)
  await planHeaderFooter('header', options.headerFirst, 'first')
  await planHeaderFooter('footer', options.footerFirst, 'first')
  await planHeaderFooter('header', options.headerEven, 'even')
  await planHeaderFooter('footer', options.footerEven, 'even')

  const sectionRefTags = new Map<number, string[]>()
  const unlinkSectionHf = (xml: string, docxIndex: number): string => {
    let out = xml
    for (const u of options.sectionHfUnlink ?? []) {
      if (u.lastBlockIndex !== docxIndex) continue
      out = removeHfReference(out, u.kind, u.variant ?? 'default')
    }
    return out
  }
  for (const edit of options.sectionHf ?? []) {
    const block = parsed.blocks.find((b) => b.docxIndex === edit.lastBlockIndex)
    const sectPr =
      block?.originalXml?.match(/<w:sectPr[^>]*\/>|<w:sectPr[\s\S]*?<\/w:sectPr>/)?.[0] ?? ''
    const refs = hfReferenceTags(sectPr, edit.kind)
    const variant = edit.variant ?? 'default'

    const existing =
      refs.find((r) => hfReferenceType(r) === variant) ??
      (variant === 'default'
        ? (refs.find((r) => hfReferenceType(r) === 'odd') ??
          refs.find((r) => hfReferenceType(r) === undefined))
        : undefined)
    const rId = existing ? hfReferenceRId(existing) : undefined
    const target = rId ? relTargets.get(rId) : undefined
    if (target) {
      const path = resolveRelationshipTargetPath(docPath, target)
      if (!path) continue
      const file = zip.file(path)
      const originalXml = hfOriginalXml(edit.hf, file ? await file.async('string') : null)
      hfParts.push({
        path,
        xml: await resolveHfNewPictures(
          path,
          editedHfPartXml(edit.kind, edit.hf, originalXml),
          edit.hf,
        ),
      })
    } else {
      let n = 1
      while (
        zip.file(`word/${edit.kind}${n}.xml`) ||
        hfParts.some((p) => p.path === `word/${edit.kind}${n}.xml`)
      )
        n++
      const filename = `${edit.kind}${n}.xml`
      const partXml = await resolveHfNewPictures(
        `word/${filename}`,
        headerFooterPartXml(edit.kind, edit.hf, undefined, null, options.pageCount),
        edit.hf,
      )
      const newRId = `rId${nextRelNum++}`
      newRels.push({ rId: newRId, type: HF_REL_TYPE[edit.kind], target: filename, external: false })
      hfParts.push({ path: `word/${filename}`, xml: partXml })
      hfOverrides.push(
        `<Override PartName="/word/${filename}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${edit.kind}+xml"/>`,
      )
      const tags = sectionRefTags.get(edit.lastBlockIndex) ?? []
      tags.push(`<w:${edit.kind}Reference w:type="${variant}" r:id="${newRId}"/>`)
      sectionRefTags.set(edit.lastBlockIndex, tags)
    }
  }

  const numberingPath = 'word/numbering.xml'
  let numberingXmlOut: string | null = null
  let numberingIsNew = false
  let numberingRelsOut: { path: string; xml: string; isNew: boolean } | null = null
  if (
    (options.numbering?.newDefs?.length ?? 0) > 0 ||
    (options.numbering?.restartNums?.length ?? 0) > 0 ||
    (options.numbering?.levelEdits?.length ?? 0) > 0 ||
    (options.numbering?.picBullets?.length ?? 0) > 0
  ) {
    const file = zip.file(numberingPath)
    let xml = file ? await file.async('string') : null
    if (xml === null) {
      xml = BLANK_NUMBERING_XML
      numberingIsNew = true
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: NUMBERING_REL_TYPE,
        target: 'numbering.xml',
        external: false,
      })
    }

    let maxAbs = -1
    for (const m of xml.matchAll(/<w:abstractNum [^>]*w:abstractNumId="(\d+)"/g)) {
      maxAbs = Math.max(maxAbs, parseInt(m[1], 10))
    }
    const absXmls: string[] = []
    const numXmls: string[] = []

    const pendingAbs = new Map<string, string>()
    for (const def of options.numbering?.newDefs ?? []) {
      const absId = String(++maxAbs)
      pendingAbs.set(`pending-${def.numId}`, absId)
      absXmls.push(abstractNumXml(absId, def.kind, def.levels))
      numXmls.push(`<w:num w:numId="${def.numId}"><w:abstractNumId w:val="${absId}"/></w:num>`)
    }
    for (const r of options.numbering?.restartNums ?? []) {
      const absId = pendingAbs.get(r.abstractNumId) ?? r.abstractNumId
      if (absId.startsWith('pending-')) continue
      const overrides = Object.entries(r.startOverrides)
        .map(
          ([ilvl, v]) =>
            `<w:lvlOverride w:ilvl="${ilvl}"><w:startOverride w:val="${v}"/></w:lvlOverride>`,
        )
        .join('')
      numXmls.push(
        `<w:num w:numId="${r.numId}"><w:abstractNumId w:val="${absId}"/>${overrides}</w:num>`,
      )
    }
    for (const edit of options.numbering?.levelEdits ?? []) {
      if (edit.abstractNumId.startsWith('pending-')) continue
      xml = replaceAbstractNumLevel(xml, edit.abstractNumId, edit.ilvl, edit.level)
    }
    if ((options.numbering?.picBullets?.length ?? 0) > 0) {
      const relsPath = 'word/_rels/numbering.xml.rels'
      const relsFile = zip.file(relsPath)
      let relsXml = relsFile
        ? await relsFile.async('string')
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
      let relNum = 1
      for (const m of relsXml.matchAll(RELATIONSHIP_ID_NUMBER))
        relNum = Math.max(relNum, parseInt(m[2], 10) + 1)
      const picXmls: string[] = []
      for (const pic of options.numbering?.picBullets ?? []) {
        const mediaPath = landMedia(pic)
        const rId = `rId${relNum++}`
        relsXml = relsXml.replace(
          '</Relationships>',
          `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${escapeXmlAttr(mediaPath.replace(/^word\//, ''))}"/></Relationships>`,
        )
        picXmls.push(numPicBulletXml(pic.id, rId))
      }

      xml = /<w:abstractNum[\s>]/.test(xml)
        ? xml.replace(/<w:abstractNum[\s>]/, (m) => picXmls.join('') + m)
        : xml.replace('</w:numbering>', `${picXmls.join('')}</w:numbering>`)
      numberingRelsOut = { path: relsPath, xml: relsXml, isNew: !relsFile }
    }

    if (absXmls.length > 0) {
      xml = /<w:num[\s>]/.test(xml)
        ? xml.replace(/<w:num[\s>]/, (m) => absXmls.join('') + m)
        : xml.replace('</w:numbering>', `${absXmls.join('')}</w:numbering>`)
    }
    xml = xml.replace('</w:numbering>', `${numXmls.join('')}</w:numbering>`)
    numberingXmlOut = xml
  }

  const stylesPath = 'word/styles.xml'
  let stylesXmlOut: string | null = null
  if (styleUpserts.length > 0 || options.defaultFonts !== undefined) {
    const file = zip.file(stylesPath)
    let xml = file
      ? await file.async('string')
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>'
    for (const up of styleUpserts) xml = upsertStyleXml(xml, up)
    stylesXmlOut = options.defaultFonts ? mergeDefaultFontsXml(xml, options.defaultFonts) : xml
  }

  const commentsPath = 'word/comments.xml'
  const commentsExtPath = 'word/commentsExtended.xml'
  let commentsXml: string | null = null
  let commentsIsNew = false
  let commentsRelsXml: string | null = null
  let commentsRelsIsNew = false
  let commentsExtXml: string | null = null
  let commentsExtIsNew = false
  if (options.comments) {
    const originals = new Map(parsed.comments.map((comment) => [comment.id, comment.paraId]))
    const threadedIds = new Set<string>()
    for (const comment of options.comments) {
      if (comment.parentId) threadedIds.add(comment.parentId)
      if (comment.parentId || comment.done !== undefined) threadedIds.add(comment.id)
    }
    const usedParaIds = new Set<string>()
    for (const value of [...originals.values(), ...options.comments.map((c) => c.paraId)]) {
      if (value) usedParaIds.add(value.toUpperCase())
    }
    let paraSeq = 0x10000000
    const withParaIds = options.comments.map((comment) => {
      const existingId = comment.paraId ?? originals.get(comment.id)
      if (existingId) return { ...comment, paraId: existingId }
      if (originals.has(comment.id) && !threadedIds.has(comment.id)) return comment
      let paraId: string
      do {
        paraId = (++paraSeq).toString(16).toUpperCase()
      } while (usedParaIds.has(paraId))
      usedParaIds.add(paraId)
      return { ...comment, paraId }
    })

    const commentsFile = zip.file(commentsPath)
    const imageRuns = new Map<string, string>()
    const imageComments = withParaIds.filter((c) => c.image)

    const originalImageBytesOf = new Map<string, string | null>()
    const keptImageRuns = new Map<string, string>()
    const originalCommentsXml = commentsFile ? await commentsFile.async('string') : null
    if (originalCommentsXml) {
      const origRelsFile = zip.file('word/_rels/comments.xml.rels')
      const origRels = origRelsFile ? await origRelsFile.async('string') : null
      for (const m of originalCommentsXml.match(/<w:comment\s[^>]*>[\s\S]*?<\/w:comment>/g) ?? []) {
        const id = /w:id="([^"]+)"/.exec(m)?.[1]
        if (!id) continue
        const blipRel = /r:embed="([^"]+)"/.exec(m)?.[1]
        const rel =
          blipRel && origRels
            ? new RegExp(`<Relationship\\b[^>]*Id="${blipRel}"[^>]*/>`).exec(origRels)?.[0]
            : undefined
        const target = rel ? /Target="([^"]+)"/.exec(rel)?.[1] : undefined
        const mediaFile = target ? zip.file(`word/${target.replace(/^\/?(?:word\/)?/, '')}`) : null
        originalImageBytesOf.set(id, mediaFile ? await mediaFile.async('base64') : null)
        const drawing = /<w:drawing>[\s\S]*?<\/w:drawing>/.exec(m)?.[0]
        if (drawing) keptImageRuns.set(id, `<w:r>${drawing}</w:r>`)
      }
    }
    if (imageComments.length > 0) {
      const commentsRelsPath = 'word/_rels/comments.xml.rels'
      const relsFile = zip.file(commentsRelsPath)
      const relsXml: string | null = relsFile ? await relsFile.async('string') : null
      if (!relsXml) commentsRelsIsNew = true
      let relSeq = 0
      for (const m of (relsXml ?? '').matchAll(/Id="rId(\d+)"/g)) {
        relSeq = Math.max(relSeq, parseInt(m[1]!, 10))
      }
      const added: string[] = []
      for (const c of imageComments) {
        const image = c.image!
        if (originalImageBytesOf.get(c.id) === image.base64) continue
        const mediaPath = landMedia({ base64: image.base64, mime: image.mime })
        usedExtensions.add(IMAGE_EXT[image.mime])
        const rId = `rId${++relSeq}`
        added.push(
          `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${mediaPath.replace(/^word\//, '')}"/>`,
        )
        const drawing = inlinePictureDrawingXml({
          rId,
          docPrId: DOCPR_ID_BASE + ++docPrSeq,
          widthPx: image.widthPx,
          heightPx: image.heightPx,
        })
        imageRuns.set(c.id, `<w:r>${drawing}</w:r>`)
      }
      commentsRelsXml = (
        relsXml ??
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
      ).replace('</Relationships>', `${added.join('')}</Relationships>`)
    }
    commentsXml = buildCommentsXml(
      withParaIds,
      commentsFile ? await commentsFile.async('string') : null,
      imageRuns,
      keptImageRuns,
    )
    if (!zip.file(commentsPath)) {
      commentsIsNew = true
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: COMMENTS_REL_TYPE,
        target: 'comments.xml',
        external: false,
      })
    }

    const needExt =
      zip.file(commentsExtPath) !== null ||
      withParaIds.some((c) => c.parentId !== undefined || c.done !== undefined)
    if (needExt) {
      commentsExtXml = buildCommentsExtendedXml(withParaIds)
      if (!zip.file(commentsExtPath)) {
        commentsExtIsNew = true
        newRels.push({
          rId: `rId${nextRelNum++}`,
          type: COMMENTS_EXT_REL_TYPE,
          target: 'commentsExtended.xml',
          external: false,
        })
      }
    }
  }

  const notesParts: Array<{ path: string; xml: string; isNew: boolean; kind: NoteKind }> = []
  const planNotes = async (kind: NoteKind, notes: NoteInfo[] | undefined) => {
    if (!notes) return
    const path = NOTE_PART_PATH[kind]
    const file = zip.file(path)
    const originalXml = file ? await file.async('string') : null
    notesParts.push({ path, xml: buildNotesXml(kind, notes, originalXml), isNew: !file, kind })
    if (!file) {
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: NOTE_REL_TYPE[kind],
        target: path.replace(/^word\//, ''),
        external: false,
      })
    }
  }
  await planNotes('footnote', options.footnotes)
  await planNotes('endnote', options.endnotes)

  let sourcesPart: { path: string; propsPath: string; xml: string; isNew: boolean } | null = null
  if (options.sources) {
    const existing = await findSourcesPart(zip)
    const xml = buildSourcesXml(
      options.sources,
      existing ? await zip.file(existing)!.async('string') : null,
    )
    if (existing) {
      const n = /item(\d+)\.xml$/.exec(existing)?.[1] ?? '1'
      sourcesPart = { path: existing, propsPath: `customXml/itemProps${n}.xml`, xml, isNew: false }
    } else {
      let n = 1
      while (zip.file(`customXml/item${n}.xml`)) n++
      sourcesPart = {
        path: `customXml/item${n}.xml`,
        propsPath: `customXml/itemProps${n}.xml`,
        xml,
        isNew: true,
      }
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: CUSTOM_XML_REL_TYPE,
        target: `../customXml/item${n}.xml`,
        external: false,
      })
    }
  }

  let themePart: { xml: string; isNew: boolean } | null = null
  if (options.themeFonts || options.themeColors) {
    const themeFile = zip.file(THEME_PART_PATH)
    if (themeFile) {
      let xml = await themeFile.async('string')
      if (options.themeFonts) xml = applyThemeFonts(xml, options.themeFonts)
      if (options.themeColors) xml = applyThemeColors(xml, options.themeColors)
      themePart = { xml, isNew: false }
    } else {
      themePart = {
        xml: buildThemeXml(
          options.themeFonts ?? { major: 'Calibri Light', minor: 'Calibri', eastAsia: '' },
          options.themeColors ?? {},
        ),
        isNew: true,
      }
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: THEME_REL_TYPE,
        target: 'theme/theme1.xml',
        external: false,
      })
    }
  }

  const retainedIndexes = new Set<number>()
  for (const block of finalBlocks) {
    if (block.kind === 'original') retainedIndexes.add(block.docxIndex)
    else if (
      (block.kind === 'xml' || block.kind === 'generated') &&
      block.docxIndex !== undefined
    ) {
      retainedIndexes.add(block.docxIndex)
    }
  }
  for (const block of parsed.blocks) {
    if (block.hidden && block.docxIndex !== null) retainedIndexes.add(block.docxIndex)
  }

  const sdtShellByIndex = new Map<number, SdtShell>()
  for (const block of parsed.blocks) {
    if (block.sdtShell && block.docxIndex !== null)
      sdtShellByIndex.set(block.docxIndex, block.sdtShell)
  }
  const insideSdtShell = (index: number, region: { start: number; end: number }): boolean => {
    const shell = sdtShellByIndex.get(index)
    const element = elements[index]
    if (!shell || !element) return false
    return (
      region.end <= element.start + shell.openXml.length ||
      region.start >= element.end - shell.closeXml.length
    )
  }
  const opaqueBefore = new Map<number, string[]>()
  const opaqueAfter = new Map<number, string[]>()
  const nestedOpaque = new Map<number, string[]>()
  const detachedOpaque: string[] = []
  for (const region of opaqueRegions) {
    if (region.start < bodyContentStart || region.end > bodyContentEnd) continue
    const containingIndex = elements.findIndex(
      (element) => region.start >= element.start && region.end <= element.end,
    )
    const xml = documentXml.slice(region.start, region.end)
    if (containingIndex !== -1) {
      if (insideSdtShell(containingIndex, region)) continue
      if (retainedIndexes.has(containingIndex)) {
        const regions = nestedOpaque.get(containingIndex) ?? []
        regions.push(xml)
        nestedOpaque.set(containingIndex, regions)
      } else {
        detachedOpaque.push(xml)
      }
      continue
    }
    let afterIndex = -1
    let beforeIndex = -1
    for (let index = 0; index < elements.length; index++) {
      if (elements[index].end <= region.start) afterIndex = index
      if (elements[index].start >= region.end) {
        beforeIndex = index
        break
      }
    }
    if (afterIndex !== -1 && retainedIndexes.has(afterIndex)) {
      const regions = opaqueAfter.get(afterIndex) ?? []
      regions.push(xml)
      opaqueAfter.set(afterIndex, regions)
    } else if (beforeIndex !== -1 && retainedIndexes.has(beforeIndex)) {
      const regions = opaqueBefore.get(beforeIndex) ?? []
      regions.push(xml)
      opaqueBefore.set(beforeIndex, regions)
    } else {
      detachedOpaque.push(xml)
    }
  }

  const unwrapTags = new Set((options.contentControls?.unwrap ?? []).map((u) => u.tag))

  interface UnwrapSlice {
    offset: number
    length: number
    xml: string
  }
  const unwrapSlicesByIndex = new Map<number, UnwrapSlice[]>()

  const unwrapShellBytes: string[] = []
  const addUnwrapSlice = (
    docxIndex: number | undefined,
    offset: number | undefined,
    xml: string,
  ): void => {
    if (!xml) return
    if (!unwrapShellBytes.includes(xml)) unwrapShellBytes.push(xml)
    if (docxIndex === undefined || offset === undefined) return
    const slices = unwrapSlicesByIndex.get(docxIndex) ?? []
    if (slices.some((slice) => slice.offset === offset && slice.length === xml.length)) return
    slices.push({ offset, length: xml.length, xml })
    unwrapSlicesByIndex.set(docxIndex, slices)
  }
  for (const block of parsed.blocks) {
    const chain = block.sdtShells ?? (block.sdtShell ? [block.sdtShell] : [])
    for (const shell of chain) {
      if (!unwrapTags.has(shell.tag)) continue
      addUnwrapSlice(shell.openBlock, shell.openOffset, shell.openXml)
      addUnwrapSlice(shell.closeBlock, shell.closeOffset, shell.closeXml)
    }
  }
  const stripUnwrappedBytes = (xml: string): string => {
    for (const bytes of unwrapShellBytes) {
      if (xml.startsWith(bytes)) xml = xml.slice(bytes.length)
      else if (xml.endsWith(bytes)) xml = xml.slice(0, xml.length - bytes.length)
    }
    return xml
  }

  const stripUnwrappedShell = (xml: string, docxIndex: number | undefined): string => {

    if (docxIndex === undefined) return stripUnwrappedBytes(xml)
    const slices = unwrapSlicesByIndex.get(docxIndex)
    if (!slices || slices.length === 0) return xml
    for (const slice of [...slices].sort((a, b) => b.offset - a.offset)) {
      if (xml.slice(slice.offset, slice.offset + slice.length) === slice.xml) {
        xml = xml.slice(0, slice.offset) + xml.slice(slice.offset + slice.length)
        continue
      }

      const at = xml.indexOf(slice.xml)
      if (at !== -1) xml = xml.slice(0, at) + xml.slice(at + slice.xml.length)
    }
    return xml
  }
  let nextControlId = nextContentControlId(documentXml)
  const controlWraps = (options.contentControls?.wrap ?? []).map((w) => {
    const shell = buildContentControlXml({
      ...w.spec,
      id: w.spec.id ?? String(nextControlId++),
    })
    const indexes = new Set(w.docxIndexes)

    let first = -1
    let last = -1
    for (let i = 0; i < finalBlocks.length; i++) {
      const docxIndex = saveBlockDocxIndex(finalBlocks[i]!)
      if (docxIndex === undefined || !indexes.has(docxIndex)) continue
      if (first === -1) first = i
      last = i
    }
    return { indexes, shell, first, last }
  })

  const parts: string[] = [...detachedOpaque]
  for (let i = 0; i < finalBlocks.length; i++) {
    const fb = finalBlocks[i]
    let xml: string
    let fbDocxIndex: number | undefined
    if (fb.kind === 'original') {
      const el = elements[fb.docxIndex]
      if (!el) throw new Error(`invalid docxIndex ${fb.docxIndex}`)
      xml = documentXml.slice(el.start, el.end)
      fbDocxIndex = fb.docxIndex
      if (unwrapSlicesByIndex.size > 0) xml = stripUnwrappedShell(xml, fb.docxIndex)
    } else if (fb.kind === 'generated') {
      if (fb.docxIndex !== undefined) fbDocxIndex = fb.docxIndex
      xml = generateParagraphXml(fb.block, genCtx)

      const shell = fb.block.sdtShell
      if (shell && !unwrapTags.has(shell.tag)) {
        xml = shell.openXml + xml + shell.closeXml
      }
    } else if (fb.kind === 'xml') {
      xml = unwrapSlicesByIndex.size > 0 ? stripUnwrappedShell(fb.xml, fb.docxIndex) : fb.xml
      fbDocxIndex = fb.docxIndex
      if (fb.replaceImage) xml = retargetImageBlip(xml, embedImageMedia(fb.replaceImage))
    } else if (fb.kind === 'chart') {
      xml = await embedChart(fb.chart, fb.extentPx)
    } else if (fb.kind === 'images') {
      xml = embedImages(fb.images)
    } else {
      xml = embedImage(fb.image)
    }
    xml = resolveNewPictures(xml)

    const refTags = fbDocxIndex !== undefined ? sectionRefTags.get(fbDocxIndex) : undefined
    if (refTags && refTags.length > 0) {
      xml = injectIntoSectPr(xml, refTags.join(''))
    }
    if (fbDocxIndex !== undefined) xml = unlinkSectionHf(xml, fbDocxIndex)

    if (options.inks !== undefined) xml = stripInkRuns(xml)

    const blockInks = inksByBlock.get(i)
    if (blockInks && /^<w:p[\s/>]/.test(xml)) {
      const injected = injectInkRunsIntoParagraph(xml, blockInks.map(inkRunXml).join(''))
      if (injected !== null) xml = injected
    }
    if (fb.revision && !new RegExp(`^<w:${fb.revision.kind}(?:\\s|>)`).test(xml)) {
      const revision = fb.revision
      const attrs =
        ` w:id="${escapeXmlAttr(revision.id ?? '0')}"` +
        ` w:author="${escapeXmlAttr(revision.author)}"` +
        (revision.date ? ` w:date="${escapeXmlAttr(revision.date)}"` : '') +
        (revision.dateUtc ? ` w16du:dateUtc="${escapeXmlAttr(revision.dateUtc)}"` : '')

      if (/^<w:p[\s/>]/.test(xml) && new RegExp(`<w:${revision.kind}[\\s>]`).test(xml)) {
        xml = markParagraphRevision(xml, revision.kind, attrs)
      } else {
        xml = `<w:${revision.kind}${attrs}>${xml}</w:${revision.kind}>`
      }
    }
    if (fbDocxIndex !== undefined && fb.kind !== 'original') {
      const nested = (nestedOpaque.get(fbDocxIndex) ?? []).join('')
      if (nested) xml = insertBeforeClosingTag(xml, nested)
    }
    if (fbDocxIndex !== undefined) {
      const leadingOpaque = (opaqueBefore.get(fbDocxIndex) ?? []).join('')
      const trailingOpaque = (opaqueAfter.get(fbDocxIndex) ?? []).join('')
      if (leadingOpaque || trailingOpaque) xml = leadingOpaque + xml + trailingOpaque
    }

    for (const wrap of controlWraps) {
      if (wrap.first === i) xml = wrap.shell.openXml + xml
      if (wrap.last === i) xml = xml + wrap.shell.closeXml
    }
    parts.push(xml)
  }

  for (const block of parsed.blocks) {
    if (block.hidden && block.docxIndex !== null) {
      const el = elements[block.docxIndex]
      let xml = documentXml.slice(el.start, el.end)
      if (xml.includes('<w:sectPr')) {
        if (options.trailingSectPr) xml = options.trailingSectPr
        if (options.trailingSectPrChange)
          xml = resolvePropChangeXml(xml, 'w:sectPrChange', options.trailingSectPrChange)
        if (options.section) xml = applySectionSettings(xml, options.section)
        if (options.sectionStartType) xml = applySectionStartType(xml, options.sectionStartType)
        if (options.pgNumType)
          xml = applyPageNumType(xml, options.pgNumType.fmt, options.pgNumType.start)
        if (options.titlePg !== undefined) xml = applyTitlePg(xml, options.titlePg)

        if (hfRefTags.length > 0) {
          xml = injectIntoSectPr(xml, hfRefTags.join(''))
        }
        xml = unlinkSectionHf(xml, block.docxIndex)
      }
      const index = block.docxIndex
      if (index !== null) {
        const leadingOpaque = (opaqueBefore.get(index) ?? []).join('')
        const trailingOpaque = (opaqueAfter.get(index) ?? []).join('')
        if (leadingOpaque || trailingOpaque) xml = leadingOpaque + xml + trailingOpaque
      }
      parts.push(xml)
    }
  }

  let newDocumentXml =
    documentXml.slice(0, bodyContentStart) +
    balanceFieldChars(parts.join('')) +
    documentXml.slice(bodyContentEnd)
  if (options.sectionLineNumbering)
    newDocumentXml = applyLineNumberingOverrides(newDocumentXml, options.sectionLineNumbering)

  if (options.hfAllSections && hfRefTags.length > 0) {
    newDocumentXml = newDocumentXml.replace(
      /(<w:sectPr(?:\s[^>]*)?>)(?!<w:headerReference|<w:footerReference)/g,
      `$1${hfRefTags.join('')}`,
    )
  }

  if (options.watermark !== undefined) {

    const inherited = new Map<string, string>()
    const touched = new Set<string>()
    const sections = [
      ...newDocumentXml.matchAll(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g),
    ]
    const replacements: string[] = []
    const even = options.evenAndOddHeaders ?? parsed.evenAndOddHeaders ?? false
    for (const match of sections) {
      let sectionXml = match[0]
      for (const ref of hfReferenceTags(sectionXml, 'header')) {
        const type = hfReferenceType(ref)
        const id = hfReferenceRId(ref)
        if (id) inherited.set(type === 'odd' || type === undefined ? 'default' : type, id)
      }
      const titleTag = /<w:titlePg\b[^>]*\/?\s*>/.exec(sectionXml)?.[0]
      const first = titleTag && !/\bw:val\s*=\s*["'](?:0|false|off)["']/.test(titleTag)
      const variants = ['default', ...(first ? ['first'] : []), ...(even ? ['even'] : [])]
      for (const variant of variants) {
        const id = inherited.get(variant)
        const target = id
          ? (relTargets.get(id) ?? newRels.find((r) => r.rId === id)?.target)
          : undefined
        let path = target ? resolveRelationshipTargetPath(docPath, target) : null
        if (!path) {

          if (options.watermark === null || id) continue
          let n = 1
          while (
            zip.file(`word/header${n}.xml`) ||
            hfParts.some((p) => p.path === `word/header${n}.xml`)
          )
            n++
          const filename = `header${n}.xml`
          path = `word/${filename}`
          const rId = `rId${nextRelNum++}`
          newRels.push({ rId, type: HF_REL_TYPE.header, target: filename, external: false })
          hfOverrides.push(
            `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
          )
          sectionXml = injectIntoSectPr(
            sectionXml,
            `<w:headerReference w:type="${variant}" r:id="${rId}"/>`,
          )
          inherited.set(variant, rId)
        }
        if (touched.has(path)) continue
        touched.add(path)

        const pending = hfParts.find((p) => p.path === path)
        const originalXml = pending?.xml ?? (await zip.file(path)?.async('string')) ?? null
        const wmXml = await watermarkXmlFor(options.watermark, path, originalXml)
        const xml = originalXml
          ? patchWatermarkInPart(originalXml, wmXml!)
          : headerFooterPartXml('header', { text: '' }, wmXml)
        if (xml === null) continue
        if (pending) pending.xml = xml
        else hfParts.push({ path, xml })
      }
      replacements.push(sectionXml)
    }
    let sectionIndex = 0
    newDocumentXml = newDocumentXml.replace(
      /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g,
      () => replacements[sectionIndex++]!,
    )
  }

  if (options.comments !== undefined) {
    newDocumentXml = removeDeletedCommentMarkers(
      newDocumentXml,
      new Set(options.comments.map((comment) => comment.id)),
    )
  }

  if (newDocumentXml.includes('<m:') && !/<w:document[^>]*xmlns:m=/.test(newDocumentXml)) {
    newDocumentXml = newDocumentXml.replace(
      /<w:document /,
      '<w:document xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ',
    )
  }

  if (
    newDocumentXml.includes(`<${REDACT_EL}`) &&
    !new RegExp(`<w:document[^>]*xmlns:${REDACT_PREFIX}=`).test(newDocumentXml)
  ) {
    const root = /<w:document\b[^>]*>/.exec(newDocumentXml)?.[0]
    if (root) {
      let next = root
      if (!/xmlns:mc=/.test(next)) {
        next = next.replace(
          '<w:document',
          '<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
        )
      }
      next = next.replace('<w:document', `<w:document xmlns:${REDACT_PREFIX}="${REDACT_NS}"`)
      const ignorable = /mc:Ignorable="([^"]*)"/.exec(next)
      if (ignorable) {
        if (!new RegExp(`\\b${REDACT_PREFIX}\\b`).test(ignorable[1] ?? '')) {
          const existing = (ignorable[1] ?? '').trim()
          next = next.replace(
            /mc:Ignorable="[^"]*"/,
            `mc:Ignorable="${existing ? `${existing} ${REDACT_PREFIX}` : REDACT_PREFIX}"`,
          )
        }
      } else {
        next = next.replace('<w:document', `<w:document mc:Ignorable="${REDACT_PREFIX}"`)
      }

      const preserve = /mc:PreserveElements="([^"]*)"/.exec(next)
      if (preserve) {
        if (!new RegExp(`\\b${REDACT_EL}\\b`).test(preserve[1] ?? '')) {
          const existing = (preserve[1] ?? '').trim()
          next = next.replace(
            /mc:PreserveElements="[^"]*"/,
            `mc:PreserveElements="${existing ? `${existing} ${REDACT_EL}` : REDACT_EL}"`,
          )
        }
      } else {
        next = next.replace('<w:document', `<w:document mc:PreserveElements="${REDACT_EL}"`)
      }
      newDocumentXml = newDocumentXml.replace(root, next)
    }
  }

  if (
    newDocumentXml.includes(' w16du:dateUtc=') &&
    !/<w:document[^>]*xmlns:w16du=/.test(newDocumentXml)
  ) {
    newDocumentXml = newDocumentXml.replace(
      /<w:document /,
      '<w:document xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" ',
    )
  }

  if (options.pageColor !== undefined) {
    newDocumentXml = applyPageColor(newDocumentXml, options.pageColor)
  }
  newDocumentXml = fillRevisionIds(newDocumentXml, genCtx.allocateRevisionId)

  const settingsPath = 'word/settings.xml'
  let settingsXml: string | null = null
  let settingsIsNew = false
  if (
    options.pageColor ||
    options.protection !== undefined ||
    options.writeProtection !== undefined ||
    options.removePersonalInfo !== undefined ||
    options.evenAndOddHeaders !== undefined ||
    options.mirrorMargins !== undefined ||
    options.trackRevisions !== undefined
  ) {
    const file = zip.file(settingsPath)
    let xml: string
    let touched = false
    if (file) {
      xml = await file.async('string')
    } else {
      xml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:settings>'
      settingsIsNew = true
      touched = true
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: SETTINGS_REL_TYPE,
        target: 'settings.xml',
        external: false,
      })
    }

    if (options.pageColor && !xml.includes('<w:displayBackgroundShape')) {
      xml = insertSettingsChild(xml, 'displayBackgroundShape', '<w:displayBackgroundShape/>')
      touched = true
    }

    if (options.protection !== undefined) {
      xml = applyProtection(xml, options.protection)
      touched = true
    }
    if (options.removePersonalInfo !== undefined) {
      xml = applyRemovePersonalInfo(xml, options.removePersonalInfo)
      touched = true
    }
    if (options.writeProtection !== undefined) {
      xml = applyWriteProtection(xml, options.writeProtection)
      touched = true
    }
    if (options.evenAndOddHeaders !== undefined) {
      xml = applyEvenAndOddHeaders(xml, options.evenAndOddHeaders)
      touched = true
    }
    if (options.mirrorMargins !== undefined) {
      xml = applySettingsFlag(xml, 'w:mirrorMargins', options.mirrorMargins)
      touched = true
    }
    if (options.trackRevisions !== undefined) {
      xml = applySettingsFlag(xml, 'w:trackRevisions', options.trackRevisions)
      touched = true
    }
    if (touched) settingsXml = xml
  }

  let relsChanged = false
  if (newRels.length > 0 && relsXml) {
    const inserts = newRels
      .map(
        (r) =>
          `<Relationship Id="${escapeXmlAttr(r.rId)}" Type="${r.type}" Target="${escapeXmlAttr(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`,
      )
      .join('')
    relsXml = relsXml.replace('</Relationships>', `${inserts}</Relationships>`)
    relsChanged = true
  }

  const contentTypesPath = '[Content_Types].xml'
  let contentTypesXml: string | null = null
  const hasNewParts =
    usedExtensions.size > 0 ||
    hfOverrides.length > 0 ||
    newChartParts.length > 0 ||
    newChartWorkbooks.length > 0 ||
    settingsIsNew ||
    commentsIsNew ||
    commentsExtIsNew ||
    numberingIsNew ||
    notesParts.some((p) => p.isNew) ||
    sourcesPart?.isNew ||
    themePart?.isNew ||
    customPropertiesIsNew
  if (hasNewParts) {
    const file = zip.file(contentTypesPath)
    if (file) {
      contentTypesXml = await file.async('string')
      const addOverride = (partName: string, contentType: string) => {
        if (!contentTypesXml!.includes(`PartName="${partName}"`)) {
          contentTypesXml = contentTypesXml!.replace(
            '</Types>',
            `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`,
          )
        }
      }
      for (const ext of usedExtensions) {
        if (!new RegExp(`Extension="${ext}"`).test(contentTypesXml)) {
          const mime = ext === 'png' ? 'image/png' : ext === 'gif' ? 'image/gif' : 'image/jpeg'
          contentTypesXml = contentTypesXml.replace(
            '</Types>',
            `<Default Extension="${ext}" ContentType="${mime}"/></Types>`,
          )
        }
      }
      for (const override of hfOverrides) {
        const partName = /PartName="([^"]+)"/.exec(override)?.[1] ?? ''
        if (!contentTypesXml.includes(`PartName="${partName}"`)) {
          contentTypesXml = contentTypesXml.replace('</Types>', `${override}</Types>`)
        }
      }
      if (commentsIsNew) {
        addOverride(
          '/word/comments.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
        )
      }
      if (commentsExtIsNew) {
        addOverride(
          '/word/commentsExtended.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
        )
      }
      if (settingsIsNew) {
        addOverride(
          '/word/settings.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
        )
      }
      if (numberingIsNew) {
        addOverride(
          '/word/numbering.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
        )
      }
      for (const part of newChartParts) addOverride(`/${part.path}`, CHART_CONTENT_TYPE)
      for (const wb of newChartWorkbooks) addOverride(`/${wb.xlsxPath}`, XLSX_CONTENT_TYPE)
      for (const part of notesParts) {
        if (part.isNew) addOverride(`/${part.path}`, NOTE_CONTENT_TYPE[part.kind])
      }
      if (sourcesPart?.isNew) {
        addOverride(
          `/${sourcesPart.propsPath}`,
          'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
        )
      }
      if (themePart?.isNew) addOverride(`/${THEME_PART_PATH}`, THEME_CONTENT_TYPE)
      if (customPropertiesIsNew) {
        addOverride(`/${CUSTOM_PROPERTIES_PATH}`, CUSTOM_PROPERTIES_CONTENT_TYPE)
      }
    }
  }

  const coreEntry = zip.file(CORE_PROPS_PATH)
  const coreXmlOut = coreEntry
    ? patchCoreProps(await coreEntry.async('string'), options.savedAt)
    : null

  const out = new JSZip()
  for (const [name, entry] of Object.entries(zip.files)) {

    if (entry.dir) continue
    const hfPart = hfParts.find((p) => p.path === name)
    if (name === docPath) {
      out.file(name, newDocumentXml, { date: entry.date })
    } else if (hfPart) {
      out.file(name, hfPart.xml, { date: entry.date })
    } else if (hfRelsOut.has(name)) {
      out.file(name, hfRelsOut.get(name)!, { date: entry.date })
    } else if (name === relsPath && relsChanged && relsXml) {
      out.file(name, relsXml, { date: entry.date })
    } else if (name === contentTypesPath && contentTypesXml !== null) {
      out.file(name, contentTypesXml, { date: entry.date })
    } else if (name === rootRelsPath && rootRelsXml !== null) {
      out.file(name, rootRelsXml, { date: entry.date })
    } else if (name === settingsPath && settingsXml !== null) {
      out.file(name, settingsXml, { date: entry.date })
    } else if (name === commentsPath && commentsXml !== null) {
      out.file(name, commentsXml, { date: entry.date })
    } else if (name === commentsExtPath && commentsExtXml !== null) {
      out.file(name, commentsExtXml, { date: entry.date })
    } else if (name === 'word/_rels/comments.xml.rels' && commentsRelsXml !== null) {
      out.file(name, commentsRelsXml, { date: entry.date })
    } else if (name === numberingPath && numberingXmlOut !== null) {
      out.file(name, numberingXmlOut, { date: entry.date })
    } else if (numberingRelsOut && name === numberingRelsOut.path) {
      out.file(name, numberingRelsOut.xml, { date: entry.date })
    } else if (name === stylesPath && stylesXmlOut !== null) {
      out.file(name, stylesXmlOut, { date: entry.date })
    } else if (notesParts.some((p) => p.path === name)) {
      out.file(name, notesParts.find((p) => p.path === name)!.xml, { date: entry.date })
    } else if (sourcesPart && name === sourcesPart.path) {
      out.file(name, sourcesPart.xml, { date: entry.date })
    } else if (themePart && name === THEME_PART_PATH) {
      out.file(name, themePart.xml, { date: entry.date })
    } else if (name === CUSTOM_PROPERTIES_PATH && customPropertiesXml !== null) {
      out.file(name, customPropertiesXml, { date: entry.date })
    } else if (name === CORE_PROPS_PATH && coreXmlOut !== null) {
      out.file(name, coreXmlOut, { date: entry.date })
    } else if (options.partXml && options.partXml[name] !== undefined) {
      out.file(name, options.partXml[name], { date: entry.date })
    } else if (options.partBinary && options.partBinary[name] !== undefined) {
      out.file(name, options.partBinary[name], { base64: true, date: entry.date })
    } else {
      out.file(name, await entry.async('uint8array'), { date: entry.date })
    }
  }
  for (const media of newMedia) {
    out.file(media.path, media.base64, { base64: true })
  }
  for (const part of hfParts) {
    if (!zip.file(part.path)) out.file(part.path, part.xml)
  }
  for (const [path, xml] of hfRelsOut) {
    if (!zip.file(path)) out.file(path, xml)
  }
  if (relsChanged && relsXml && !zip.file(relsPath)) {
    out.file(relsPath, relsXml)
  }
  if (commentsIsNew && commentsXml !== null) {
    out.file(commentsPath, commentsXml)
  }
  if (commentsExtIsNew && commentsExtXml !== null) {
    out.file(commentsExtPath, commentsExtXml)
  }
  if (commentsRelsIsNew && commentsRelsXml !== null) {
    out.file('word/_rels/comments.xml.rels', commentsRelsXml)
  }
  if (numberingIsNew && numberingXmlOut !== null) {
    out.file(numberingPath, numberingXmlOut)
  }
  if (numberingRelsOut?.isNew) {
    out.file(numberingRelsOut.path, numberingRelsOut.xml)
  }
  if (stylesXmlOut !== null && !zip.file(stylesPath)) {
    out.file(stylesPath, stylesXmlOut)
  }
  if (settingsIsNew && settingsXml !== null) {
    out.file(settingsPath, settingsXml)
  }
  for (const part of newChartParts) {
    out.file(part.path, part.xml)
  }
  for (const wb of newChartWorkbooks) {
    if (!zip.file(wb.relsPath)) {
      out.file(wb.relsPath, wb.relsXml)
    }
    out.file(wb.xlsxPath, wb.base64, { base64: true })
  }
  for (const part of notesParts) {
    if (part.isNew) out.file(part.path, part.xml)
  }
  if (sourcesPart?.isNew) {
    out.file(sourcesPart.path, sourcesPart.xml)
    out.file(sourcesPart.propsPath, buildSourcesItemPropsXml())
    const relsName = sourcesPart.path.replace(/^customXml\//, '').replace(/\.xml$/, '')
    out.file(
      `customXml/_rels/${relsName}.xml.rels`,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="${sourcesPart.propsPath.replace(/^customXml\//, '')}"/>` +
        '</Relationships>',
    )
  }
  if (themePart?.isNew) {
    out.file(THEME_PART_PATH, themePart.xml)
  }
  if (customPropertiesIsNew && customPropertiesXml !== null) {
    out.file(CUSTOM_PROPERTIES_PATH, customPropertiesXml)
  }

  const sourceDocumentFile = zip.file(docPath)
  await cleanupDocxOwnedResources(
    out,
    docPath,
    sourceDocumentFile
      ? referencedRelationshipIds(await sourceDocumentFile.async('string'))
      : undefined,
  )
  await cleanStoryMoveRanges(out, docPath)
  if (scrubPersonalInfo) await scrubPersonalMetadata(out)

  if (options.removeParts) await applyRemoveParts(out, options.removeParts)

  if (options.properties) await applyPropertyChanges(out, options.properties)

  for (const [name, entry] of Object.entries(out.files)) if (entry.dir) delete out.files[name]
  return out.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  })
}

function insertBeforeClosingTag(xml: string, content: string): string {
  const close = xml.lastIndexOf('</')
  return close === -1 ? xml + content : xml.slice(0, close) + content + xml.slice(close)
}

function opaqueMarkupEnd(xml: string, start: number): number | null {
  if (xml.startsWith('<!--', start)) {
    const at = xml.indexOf('-->', start + 4)
    return at === -1 ? xml.length : at + 3
  }
  if (xml.startsWith('<![CDATA[', start)) {
    const at = xml.indexOf(']]>', start + 9)
    return at === -1 ? xml.length : at + 3
  }
  if (xml.startsWith('<?', start)) {
    const at = xml.indexOf('?>', start + 2)
    return at === -1 ? xml.length : at + 2
  }
  if (!xml.startsWith('<!', start)) return null
  let quote = ''
  let subsetDepth = 0
  for (let index = start + 2; index < xml.length; index += 1) {
    const character = xml[index]
    if (quote) {
      if (character === quote) quote = ''
    } else if (character === '"' || character === "'") {
      quote = character
    } else if (character === '[') {
      subsetDepth += 1
    } else if (character === ']') {
      subsetDepth = Math.max(0, subsetDepth - 1)
    } else if (character === '>' && subsetDepth === 0) {
      return index + 1
    }
  }
  return xml.length
}

function xmlTagEnd(xml: string, start: number): number {
  let quote = ''
  for (let index = start + 1; index < xml.length; index += 1) {
    const character = xml[index]
    if (quote) {
      if (character === quote) quote = ''
    } else if (character === '"' || character === "'") {
      quote = character
    } else if (character === '>') {
      return index + 1
    }
  }
  return xml.length
}

function removeDeletedCommentMarkers(xml: string, liveIds: Set<string>): string {
  let out = ''
  let cursor = 0
  while (cursor < xml.length) {
    const start = xml.indexOf('<', cursor)
    if (start === -1) return out + xml.slice(cursor)
    out += xml.slice(cursor, start)
    const opaqueEnd = opaqueMarkupEnd(xml, start)
    if (opaqueEnd !== null) {
      out += xml.slice(start, opaqueEnd)
      cursor = opaqueEnd
      continue
    }
    const end = xmlTagEnd(xml, start)
    const tag = xml.slice(start, end)
    const match = /^<w:(commentRangeStart|commentRangeEnd|commentReference)\b/.exec(tag)
    const id = /\bw:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(tag)
    if (match && id && !liveIds.has(id[1] ?? id[2])) {
      const name = match[1]!
      if (tag.endsWith('/>')) {
        cursor = end
        continue
      }
      const close = new RegExp(`^\\s*</w:${name}\\s*>`).exec(xml.slice(end))
      if (close) {
        cursor = end + close[0].length
        continue
      }
    }
    out += tag
    cursor = end
  }
  return out
}

function withWatermarkNs(openTag: string): string {
  let out = openTag
  for (const ns of [
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
    'xmlns:v="urn:schemas-microsoft-com:vml"',
    'xmlns:o="urn:schemas-microsoft-com:office:office"',
    'xmlns:w10="urn:schemas-microsoft-com:office:word"',
  ]) {
    if (!out.includes(ns.split('=')[0] + '=')) out = out.replace(/>$/, ` ${ns}>`)
  }
  return out
}

function patchWatermarkInPart(originalXml: string, watermarkXml: string): string | null {
  const open = /<w:hdr[^>]*>/.exec(originalXml)?.[0]
  if (!open) return null
  const openIdx = originalXml.indexOf(open)
  const closeIdx = originalXml.lastIndexOf('</w:hdr>')
  if (closeIdx < 0) return null
  const prefix = originalXml.slice(0, openIdx)
  const inner = originalXml.slice(openIdx + open.length, closeIdx)
  const kept = splitXmlChildren(inner).filter((c) => !isWatermarkChild(c))
  const rootOpen = watermarkXml ? withWatermarkNs(open) : open
  return `${prefix}${rootOpen}${watermarkXml}${kept.map((c) => c.xml).join('')}</w:hdr>`
}

function hfOriginalXml(hf: HeaderFooter, originalXml: string | null): string | null {
  if (!originalXml || !hf.revisionsResolved?.length) return originalXml
  return applyRevisionResolutions(originalXml, hf.revisionsResolved)
}

function headerFooterPartXml(
  kind: 'header' | 'footer',
  hf: HeaderFooter,
  watermarkXml: string | undefined = undefined,
  originalXml: string | null = null,
  pageCount = 1,
): string {
  const root = kind === 'header' ? 'w:hdr' : 'w:ftr'
  const textRun = (t: string) =>
    t ? `<w:r><w:t xml:space="preserve">${escapeXmlText(t)}</w:t></w:r>` : ''
  const pageField =
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>1</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const numPagesField =
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    `<w:r><w:t>${Math.max(1, Math.round(pageCount))}</w:t></w:r>` +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const sectionPagesField =
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> SECTIONPAGES </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>1</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const totalMarksRe = new RegExp(`([${TOTAL_PAGES_MARK}${SECTION_PAGES_MARK}])`)
  let content: string

  let cellPatches: (tblIndex: number) => Array<Array<CellParaPatch[] | null> | null> | null = () =>
    null
  if (hf.paras) {

    const hasPageMark = hf.paras.some((p) =>
      [p.runs, ...(p.cells?.flatMap((c) => c.paras) ?? [])].some((rs) =>
        rs.some((r) => r.text.includes(PAGE_MARK)),
      ),
    )
    let pageEmitted = !hf.pageNumber || hasPageMark
    const hfRunsXml = (paraRuns: Run[]): string => {
      let runs = ''
      for (const run of paraRuns) {
        if (
          run.text.includes(TOTAL_PAGES_MARK) ||
          run.text.includes(SECTION_PAGES_MARK) ||
          run.text.includes(PAGE_MARK) ||
          (!pageEmitted && run.text.includes('#'))
        ) {

          run.text.split(totalMarksRe).forEach((seg, k) => {
            if (k % 2 === 1) {
              runs += seg === SECTION_PAGES_MARK ? sectionPagesField : numPagesField
              return
            }
            if (seg.includes(PAGE_MARK)) {
              seg.split(PAGE_MARK).forEach((piece, j) => {
                if (j > 0) runs += pageField
                if (piece) runs += inlineRunsXml([{ ...run, text: piece }])
              })
            } else if (!pageEmitted && seg.includes('#')) {
              const [before, ...rest] = seg.split('#')
              runs +=
                inlineRunsXml(before ? [{ ...run, text: before }] : []) +
                pageField +
                inlineRunsXml(rest.join('#') ? [{ ...run, text: rest.join('#') }] : [])
              pageEmitted = true
            } else if (seg) {
              runs += inlineRunsXml([{ ...run, text: seg }])
            }
          })
        } else {
          runs += inlineRunsXml([run])
        }
      }
      return runs
    }

    const rowParas = (para: HfParagraph): string =>
      (para.cells ?? [])
        .flatMap((cell) => (cell.paras.length > 0 ? cell.paras : [[]]))
        .map((runs) => `<w:p>${hfRunsXml(runs)}</w:p>`)
        .join('')
    content = hf.paras

      .filter((para) => !(para.lineOnly && originalXml && para.runs.length === 0))
      .map((para) => {
        if (para.cells) return originalXml ? '' : rowParas(para)

        const pPr = mergePPrFormat('<w:pPr/>', para)
        return `<w:p>${pPr}${hfRunsXml(para.runs)}</w:p>`
      })
      .join('')
    if (!pageEmitted) content += `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${pageField}</w:p>`
    const paras = hf.paras
    cellPatches = (tblIndex) => {
      const grid: Array<Array<CellParaPatch[] | null> | null> = []
      for (const para of paras) {
        const tr = para.row?.source?.tbl === tblIndex ? para.row.source.tr : undefined
        if (tr === undefined || !para.cells?.some((c) => c.rewrite)) continue
        grid[tr] = para.cells.map((cell) =>
          cell.rewrite
            ? (cell.paras.length > 0 ? cell.paras : [[]]).map((runs, k) => ({
                runs,
                xml: hfRunsXml(runs),
                ...(cell.rewriteFormat?.includes(k)
                  ? { format: cell.paraProps?.[k] ?? {}, original: cell.priorParaProps?.[k] }
                  : {}),
              }))
            : null,
        )
      }
      return grid.length > 0 ? grid : null
    }
  } else {
    const textWithTotal = (t: string) =>
      t
        .split(SECTION_PAGES_MARK)
        .map((s) => s.split(TOTAL_PAGES_MARK).map(textRun).join(numPagesField))
        .join(sectionPagesField)
    const runs: string[] = []
    if (hf.text.includes(PAGE_MARK)) {
      runs.push(hf.text.split(PAGE_MARK).map(textWithTotal).join(pageField))
    } else if (hf.pageNumber && hf.text.includes('#')) {
      const [before, ...rest] = hf.text.split('#')
      runs.push(textWithTotal(before), pageField, textWithTotal(rest.join('#')))
    } else {
      if (hf.text) runs.push(textWithTotal(hf.text + (hf.pageNumber ? ' ' : '')))
      if (hf.pageNumber) runs.push(pageField)
    }
    content = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${runs.join('')}</w:p>`
  }
  const body = `${watermarkXml ?? ''}${content}`

  if (originalXml) {
    const open = new RegExp(`<${root}[^>]*>`).exec(originalXml)?.[0]
    const closeIdx = originalXml.lastIndexOf(`</${root}>`)
    if (open && closeIdx >= 0) {
      const openIdx = originalXml.indexOf(open)
      const children = splitXmlChildren(originalXml.slice(openIdx + open.length, closeIdx))

      const isModelledPictures = (xml: string) =>
        /<w:t[\s>]/.test(xml) &&
        !/<w:pict[\s>]|<w:object[\s>]|<wp:anchor[\s>]/.test(xml) &&
        (xml.match(/<w:drawing[\s>][\s\S]*?<\/w:drawing>/g) ?? []).every(
          (d) => d.includes('<wp:inline') && d.includes('<a:blip'),
        )
      const isProtectedPara = (xml: string) =>
        /<w:drawing[\s>]|<w:pict[\s>]|<w:object[\s>]/.test(xml) && !isModelledPictures(xml)
      const isTextPara = (c: { name: string; xml: string }) =>
        c.name === 'w:p' && !isWatermarkChild(c) && !isProtectedPara(c.xml)
      if (children.some((c) => !isTextPara(c))) {
        const parts: string[] = []
        let injected = false

        let tblIndex = 0
        const patchTable = (xml: string): string => {
          const grid = cellPatches(tblIndex++)
          return grid ? patchTableCellTexts(xml, grid) : xml
        }
        const openOf = (xml: string) => /^<[^>]*>/.exec(xml)?.[0] ?? ''
        const closeOf = (xml: string) => /<\/[^>]*>$/.exec(xml)?.[0] ?? ''
        const rewrap = (xml: string, children: string[]) =>
          `${openOf(xml)}${children.join('')}${closeOf(xml)}`
        const innerXml = (xml: string) =>
          xml.slice(openOf(xml).length, xml.length - closeOf(xml).length)
        const patchSdt = (sdtXml: string): string =>
          rewrap(
            sdtXml,
            splitXmlChildren(innerXml(sdtXml)).map((inner) =>
              inner.name !== 'w:sdtContent'
                ? inner.xml
                : rewrap(
                    inner.xml,
                    splitXmlChildren(innerXml(inner.xml)).map((c) =>
                      c.name === 'w:tbl'
                        ? patchTable(c.xml)
                        : c.name === 'w:sdt'
                          ? patchSdt(c.xml)
                          : c.xml,
                    ),
                  ),
            ),
          )
        for (const c of children) {
          if (isTextPara(c)) {
            if (!injected) {
              parts.push(body)
              injected = true
            }
          } else if (isWatermarkChild(c) && watermarkXml !== undefined) { /* The replacement watermark is emitted separately. */ } else if (c.name === 'w:tbl') {
            parts.push(patchTable(c.xml))
          } else if (c.name === 'w:sdt') {
            parts.push(patchSdt(c.xml))
          } else {
            parts.push(c.xml)
          }
        }
        if (!injected) parts.unshift(body)
        const rootOpen = watermarkXml ? withWatermarkNs(open) : open
        return `${originalXml.slice(0, openIdx)}${rootOpen}${parts.join('')}</${root}>`
      }
    }
  }
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<${root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"` +
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
    `${WATERMARK_NS}>` +
    `${body}</${root}>`
  )
}

const COMMENTS_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'

function commentXmlWithParaId(xml: string, paraId: string | undefined): string {
  if (!paraId) return xml
  const bodyStart = xmlTagEnd(xml, 0)
  const bodyEnd = xml.lastIndexOf('</w:comment>')
  const attribute = ` w14:paraId="${escapeXmlAttr(paraId)}"`
  let cursor = bodyStart
  let lastParagraph = -1
  for (const child of splitXmlChildren(xml.slice(bodyStart, bodyEnd))) {
    const start = xml.indexOf(child.xml, cursor)
    if (child.name === 'w:p') lastParagraph = start
    cursor = start + child.xml.length
  }
  if (lastParagraph < 0)
    return `${xml.slice(0, bodyEnd)}<w:p${attribute}/>${xml.slice(bodyEnd)}`
  const end = xmlTagEnd(xml, lastParagraph)
  const tag = xml.slice(lastParagraph, end)
  if (/\s+w14:paraId\s*=/.test(tag)) return xml
  const nameEnd = lastParagraph + '<w:p'.length
  return `${xml.slice(0, nameEnd)}${attribute}${xml.slice(nameEnd)}`
}

function buildCommentsXml(
  comments: CommentInfo[],
  originalXml: string | null,

  imageRuns?: ReadonlyMap<string, string>,

  keptImageRuns?: ReadonlyMap<string, string>,
): string {
  const originals = new Map<string, { text: string; xml: string }>()
  if (originalXml) {
    for (const m of originalXml.match(/<w:comment\s[^>]*>[\s\S]*?<\/w:comment>/g) ?? []) {
      const id = /w:id="([^"]+)"/.exec(m)?.[1]
      if (id) originals.set(id, { text: commentPlainText(m), xml: m })
    }
  }
  const body = comments
    .map((c) => {
      const orig = originals.get(c.id)

      if (orig && orig.text === c.text && !imageRuns?.has(c.id))
        return commentXmlWithParaId(orig.xml, c.paraId)
      if (orig && !imageRuns?.has(c.id)) {

        const patched = patchParagraphTexts(orig.xml, c.text)
        if (patched !== null) return commentXmlWithParaId(patched, c.paraId)
      }
      const attrs =
        `w:id="${escapeXmlAttr(c.id)}" w:author="${escapeXmlAttr(c.author)}"` +
        (c.initials ? ` w:initials="${escapeXmlAttr(c.initials)}"` : '') +
        (c.date ? ` w:date="${escapeXmlAttr(c.date)}"` : '')
      const lines = c.text.split('\n')
      const paras = lines.map((line, i) => {

        const pid =
          i === lines.length - 1 && c.paraId ? ` w14:paraId="${escapeXmlAttr(c.paraId)}"` : ''
        return `<w:p${pid}><w:r><w:t xml:space="preserve">${escapeXmlText(line)}</w:t></w:r></w:p>`
      })

      const run = imageRuns?.get(c.id) ?? keptImageRuns?.get(c.id)
      if (run && paras.length > 0) {
        paras[paras.length - 1] = paras[paras.length - 1]!.replace(/<\/w:p>$/, `${run}</w:p>`)
      }
      return `<w:comment ${attrs}>${paras.join('')}</w:comment>`
    })
    .join('')

  const ns = rootAttributes(originalXml, 'w:comments', COMMENTS_NS, {
    w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
    ...((imageRuns && imageRuns.size > 0) || (keptImageRuns && keptImageRuns.size > 0)
      ? {
          wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
          r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        }
      : {}),
  })
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments ${ns}>${body}</w:comments>`
}

function buildCommentsExtendedXml(comments: CommentInfo[]): string {
  const paraIdOf = new Map(comments.map((c) => [c.id, c.paraId]))
  const body = comments
    .filter((c) => c.paraId)
    .map((c) => {
      const parentParaId = c.parentId ? paraIdOf.get(c.parentId) : undefined
      return (
        `<w15:commentEx w15:paraId="${escapeXmlAttr(c.paraId!)}"` +
        (parentParaId ? ` w15:paraIdParent="${escapeXmlAttr(parentParaId)}"` : '') +
        ` w15:done="${c.done ? '1' : '0'}"/>`
      )
    })
    .join('')
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<w15:commentsEx xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
    ' xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w15">' +
    `${body}</w15:commentsEx>`
  )
}

function commentPlainText(commentXml: string): string {
  const paras: string[] = []

  const pRe = /<w:p(?:\s[^>]*)?\/>|<w:p[\s>][\s\S]*?<\/w:p>/g
  let p: RegExpExecArray | null
  while ((p = pRe.exec(commentXml)) !== null) {
    const texts: string[] = []
    const tRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g
    let t: RegExpExecArray | null
    while ((t = tRe.exec(p[0])) !== null) texts.push(t[1])
    paras.push(
      texts
        .join('')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&'),
    )
  }
  return paras.join('\n')
}

function applyProtection(xml: string, protection: DocProtection | null): string {

  let out = xml.replace(
    /<w:documentProtection(?=[\s/>])[^>]*?(?:\/\s*>|>\s*<\/w:documentProtection\s*>)/,
    '',
  )
  if (protection) {
    const crypt = protection.hash
      ? ' w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny"' +
        ` w:cryptAlgorithmSid="${protection.algorithmSid ?? 14}"` +
        ` w:cryptSpinCount="${protection.spinCount ?? 100000}"` +
        ` w:hash="${escapeXmlAttr(protection.hash)}"` +
        (protection.salt ? ` w:salt="${escapeXmlAttr(protection.salt)}"` : '')
      : ''
    const tag =
      `<w:documentProtection w:edit="${escapeXmlAttr(protection.edit)}"` +
      (protection.enforced ? ' w:enforcement="1"' : '') +
      crypt +
      '/>'
    out = insertSettingsChild(out, 'documentProtection', tag)
  }
  return out
}

function applyWriteProtection(xml: string, wp: WriteProtection | null): string {

  let out = xml.replace(
    /<w:writeProtection(?=[\s/>])[^>]*?(?:\/\s*>|>\s*<\/w:writeProtection\s*>)/,
    '',
  )
  if (wp && (wp.recommended || wp.hash)) {
    const crypt = wp.hash
      ? ' w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny"' +
        ` w:cryptAlgorithmSid="${wp.algorithmSid ?? 14}"` +
        ` w:cryptSpinCount="${wp.spinCount ?? 100000}"` +
        ` w:hash="${escapeXmlAttr(wp.hash)}"` +
        (wp.salt ? ` w:salt="${escapeXmlAttr(wp.salt)}"` : '')
      : ''
    const tag = `<w:writeProtection${wp.recommended ? ' w:recommended="1"' : ''}${crypt}/>`
    out = insertSettingsChild(out, 'writeProtection', tag)
  }
  return out
}

function applyRemovePersonalInfo(xml: string, on: boolean): string {
  const prefixes = namespacePrefixes(xml, WORDPROCESSINGML_NAMESPACES)
  const prefix = prefixes.find(Boolean) ?? (prefixes.includes('') ? '' : 'w')
  const propertyName = prefix ? `${prefix}:removePersonalInformation` : 'removePersonalInformation'
  const escapedProperty = regexEscape(propertyName)
  const out = xml.replace(
    new RegExp(`<${escapedProperty}\\b[^>]*(?:\\/\\s*>|>\\s*<\\/${escapedProperty}\\s*>)`, 'g'),
    '',
  )
  if (!on) return out
  return insertSettingsChild(out, 'removePersonalInformation', `<${propertyName}/>`)
}

const WORDPROCESSINGML_NAMESPACES = [
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
] as const
const CORE_PROPERTIES_NAMESPACE =
  'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
const DUBLIN_CORE_NAMESPACE = 'http://purl.org/dc/elements/1.1/'
const EXTENDED_PROPERTIES_NAMESPACES = [
  'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
] as const
const PEOPLE_NAMESPACE = 'http://schemas.microsoft.com/office/word/2012/wordml'

const regexEscape = (value: string): string => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

function mapXmlStartTags(xml: string, rewrite: (tag: string) => string): string {
  let out = ''
  let cursor = 0
  while (cursor < xml.length) {
    const start = xml.indexOf('<', cursor)
    if (start < 0) return out + xml.slice(cursor)
    out += xml.slice(cursor, start)

    const opaqueEnd = opaqueMarkupEnd(xml, start)
    if (opaqueEnd !== null) {
      out += xml.slice(start, opaqueEnd)
      cursor = opaqueEnd
      continue
    }

    const end = xmlTagEnd(xml, start)
    const tag = xml.slice(start, end)
    out += tag.startsWith('</') || tag.startsWith('<!') ? tag : rewrite(tag)
    cursor = end
  }
  return out
}

function namespacePrefixes(xml: string, namespaces: readonly string[]): string[] {
  const wanted = new Set(namespaces)
  const found = new Set<string>()
  const declaration = /\bxmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*(["'])([^"']*)\2/g
  let match: RegExpExecArray | null
  while ((match = declaration.exec(xml)) !== null) {
    if (wanted.has(match[3])) found.add(match[1] ?? '')
  }
  return [...found]
}

function replaceQualifiedAttributes(
  xml: string,
  prefixes: readonly string[],
  replacements: Readonly<Record<string, string>>,
): string {
  const qualifiedPrefixes = prefixes.filter(Boolean)
  if (qualifiedPrefixes.length === 0) return xml
  const prefixPattern = qualifiedPrefixes.map(regexEscape).join('|')
  const localPattern = Object.keys(replacements).map(regexEscape).join('|')
  const attribute = new RegExp(
    `(\\b(?:${prefixPattern}):(${localPattern})\\s*=\\s*)(["'])([\\s\\S]*?)\\3`,
    'g',
  )
  return mapXmlStartTags(xml, (tag) =>
    tag.replace(
      attribute,
      (_whole, start: string, localName: string, quote: string) =>
        `${start}${quote}${replacements[localName]}${quote}`,
    ),
  )
}

function replaceUnqualifiedAttributes(
  xml: string,
  replacements: Readonly<Record<string, string>>,
): string {
  const localPattern = Object.keys(replacements).map(regexEscape).join('|')
  const attribute = new RegExp(`(\\s(${localPattern})\\s*=\\s*)(["'])([\\s\\S]*?)\\3`, 'g')
  return mapXmlStartTags(xml, (tag) =>
    tag.replace(
      attribute,
      (_whole, start: string, localName: string, quote: string) =>
        `${start}${quote}${replacements[localName]}${quote}`,
    ),
  )
}

function clearQualifiedElements(
  xml: string,
  namespaces: readonly string[],
  localNames: readonly string[],
): string {
  const qNames = namespacePrefixes(xml, namespaces).flatMap((prefix) =>
    localNames.map((localName) => (prefix ? `${prefix}:${localName}` : localName)),
  )
  let out = xml
  for (const qName of qNames) {
    const escaped = regexEscape(qName)
    out = out.replace(
      new RegExp(`(<${escaped}\\b[^>]*>)[\\s\\S]*?(<\\/${escaped}\\s*>)`, 'g'),
      '$1$2',
    )
  }
  return out
}

function scrubWordprocessingMetadata(xml: string): string {
  const prefixes = namespacePrefixes(xml, WORDPROCESSINGML_NAMESPACES)
  if (prefixes.length === 0) return xml
  const replacements = { author: 'Author', initials: 'A' }
  return replaceUnqualifiedAttributes(
    replaceQualifiedAttributes(xml, prefixes, replacements),
    replacements,
  )
}

function scrubPeopleMetadata(xml: string): string {
  const prefixes = namespacePrefixes(xml, [PEOPLE_NAMESPACE])
  if (prefixes.length === 0) return xml
  let out = xml
  for (const prefix of prefixes) {
    const qName = prefix ? `${prefix}:person` : 'person'
    const escaped = regexEscape(qName)
    out = out.replace(
      new RegExp(`<${escaped}\\b[^>]*(?:\\/\\s*>|>[\\s\\S]*?<\\/${escaped}\\s*>)`, 'g'),
      '',
    )
  }
  return out
}

const MOVE_STORY_PART_RE = /^word\/(?:header|footer)[^/]*\.xml$/i

async function cleanStoryMoveRanges(zip: JSZip, documentPath: string): Promise<void> {
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/\.xml$/i.test(name)) continue
    if (
      name !== documentPath &&
      !MOVE_STORY_PART_RE.test(name) &&
      !/^word\/(?:footnotes|endnotes)\.xml$/i.test(name) &&
      name !== 'word/glossary/document.xml'
    )
      continue
    const xml = await entry.async('string')
    const cleaned = cleanMoveRangeMarkers(xml)
    if (cleaned.removed > 0) zip.file(name, cleaned.xml, { date: entry.date })
  }
}

async function scrubPersonalMetadata(zip: JSZip): Promise<void> {
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/\.xml$/i.test(name)) continue
    const isCustomData = name.startsWith('customXml/') || name === 'docProps/custom.xml'
    const isCore = name === CORE_PROPS_PATH
    const isApp = name === 'docProps/app.xml'
    const isPeople = name === 'word/people.xml'
    if (isCustomData) continue

    const original = await entry.async('string')
    let scrubbed = scrubWordprocessingMetadata(original)
    if (isCore) {
      scrubbed = clearQualifiedElements(scrubbed, [DUBLIN_CORE_NAMESPACE], ['creator'])
      scrubbed = clearQualifiedElements(scrubbed, [CORE_PROPERTIES_NAMESPACE], ['lastModifiedBy'])
    }
    if (isApp) {
      scrubbed = clearQualifiedElements(scrubbed, EXTENDED_PROPERTIES_NAMESPACES, [
        'Manager',
        'Company',
      ])
    }
    if (isPeople) scrubbed = scrubPeopleMetadata(scrubbed)
    if (scrubbed !== original) zip.file(name, scrubbed, { date: entry.date })
  }
}

export function removeHfReference(
  sectXml: string,
  kind: 'header' | 'footer',
  variant: 'default' | 'first' | 'even',
): string {
  return sectXml.replace(new RegExp(`<w:${kind}Reference\\b[^>]*/>`, 'g'), (tag) => {

    const m = /\bw:type=(?:"([^"]+)"|'([^']*)')/.exec(tag)
    const type = m?.[1] ?? m?.[2]
    const isDefault = type === undefined || type === 'default' || type === 'odd'
    return (variant === 'default' ? isDefault : type === variant) ? '' : tag
  })
}

function applySettingsFlag(xml: string, tag: string, on: boolean): string {

  const out = xml.replace(new RegExp(`<${tag}(?=[\\s/>])[^>]*>(?:<\\/${tag}>)?`), '')
  if (!on) return out
  return insertSettingsChild(out, tag.slice(tag.indexOf(':') + 1), `<${tag}/>`)
}

function applyEvenAndOddHeaders(xml: string, on: boolean): string {
  const out = xml.replace(/<w:evenAndOddHeaders(?=[\s/>])[^>]*>(?:<\/w:evenAndOddHeaders>)?/, '')
  return on ? insertSettingsChild(out, 'evenAndOddHeaders', '<w:evenAndOddHeaders/>') : out
}

function applyPageColor(documentXml: string, color: string | null): string {

  let xml = documentXml.replace(
    /<w:background[^>]*\/>|<w:background[^>]*>[\s\S]*?<\/w:background>/g,
    '',
  )
  if (color) {
    xml = xml.replace(/(<w:document[^>]*>)/, `$1<w:background w:color="${escapeXmlAttr(color)}"/>`)
  }
  return xml
}

function maxRelId(relsXml: string | null): number {
  if (!relsXml) return 1000
  let max = 0
  for (const match of relsXml.matchAll(RELATIONSHIP_ID_NUMBER)) {
    const n = parseInt(match[2], 10)
    if (n > max) max = n
  }
  return max
}

function nextImageSeq(zip: JSZip): number {
  let max = 0
  for (const name of Object.keys(zip.files)) {
    const m = /^word\/media\/aidocs(\d+)\./.exec(name)
    if (m) max = Math.max(max, parseInt(m[1], 10))
  }
  return max + 1
}

function maxDocPrId(documentXml: string): number {
  let max = 0

  for (const m of documentXml.matchAll(DRAWING_DOCPR_ID)) max = Math.max(max, parseInt(m[2], 10))
  return max
}

function nextBookmarkIdAllocator(documentXml: string): (name: string) => number {
  let next = maxBookmarkId(documentXml) + 1
  return () => next++
}

function markParagraphRevision(paragraphXml: string, kind: 'ins' | 'del', attrs: string): string {
  const record = `<w:${kind}${attrs}/>`
  const selfClosed = /^<w:p\/>/.test(paragraphXml)
  const open = selfClosed ? '<w:p>' : paragraphXml.slice(0, paragraphXml.indexOf('>') + 1)
  const rest = selfClosed ? paragraphXml.slice('<w:p/>'.length) : paragraphXml.slice(open.length)
  const pPrAt = rest.search(/<w:pPr(?:\s|>)/)
  if (pPrAt !== -1) {

    const marked = new RegExp(`<w:rPr[\\s>]((?:(?!</w:rPr>)[\\s\\S])*)<w:${kind}[\\s/]`).test(rest)
    if (marked) return paragraphXml
  }
  if (pPrAt === -1) {
    return `${open}<w:pPr><w:rPr>${record}</w:rPr></w:pPr>${rest}`
  }
  const rPrAt = rest.indexOf('<w:rPr', pPrAt)
  const pPrCloseAt = rest.indexOf('</w:pPr>', pPrAt)
  if (rPrAt !== -1 && (pPrCloseAt === -1 || rPrAt < pPrCloseAt)) {

    const rPrOpenEnd = rest.indexOf('>', rPrAt) + 1
    return rest.slice(0, rPrOpenEnd) + record + rest.slice(rPrOpenEnd)
  }

  const changeAt = rest.indexOf('<w:pPrChange', pPrAt)
  const at = changeAt !== -1 && (pPrCloseAt === -1 || changeAt < pPrCloseAt) ? changeAt : pPrCloseAt
  if (at === -1) return `${open}<w:pPr><w:rPr>${record}</w:rPr></w:pPr>${rest}`
  return open + rest.slice(0, at) + `<w:rPr>${record}</w:rPr>` + rest.slice(at)
}

function nextRevisionIdAllocator(partsXml: string[], floor = 0): () => string {
  let next = Math.max(9001, floor)
  for (const xml of partsXml)
    for (const m of xml.matchAll(/\bw:id\s*=\s*["'](\d+)["']/g))
      next = Math.max(next, parseInt(m[1], 10) + 1)
  return () => String(next++)
}

const STORY_PART_RE = /^word\/(?:header|footer|footnotes|endnotes|comments)\d*\.xml$/

function storyPartsXml(zip: JSZip): Promise<string[]> {
  return Promise.all(zip.file(STORY_PART_RE).map((f) => f.async('string')))
}

function fillRevisionIds(xml: string, allocate: () => string): string {
  return xml.replace(
    /(<w:(?:ins|del|cellIns|cellDel)\b[^>]*?\sw:id=)""/g,
    (_, head) => `${head}"${allocate()}"`,
  )
}

function maxBookmarkId(documentXml: string): number {
  let max = 0

  for (const m of documentXml.matchAll(BOOKMARK_ID)) max = Math.max(max, parseInt(m[2], 10))
  return max
}

function nextDocPrSeq(zip: JSZip, documentXml: string): number {
  return Math.max(nextImageSeq(zip), maxDocPrId(documentXml) - DOCPR_ID_BASE)
}

function retargetImageBlip(xml: string, rId: string): string {
  const blip = /<a:blip\b[^>]*\/?>/.exec(xml)
  if (!blip) return xml
  let tag = blip[0]

  if (/r:embed="/.test(tag))
    tag = tag.replace(/r:embed="[^"]*"/, `r:embed="${rId}"`).replace(/\s+r:link="[^"]*"/, '')
  else if (/r:link="/.test(tag)) tag = tag.replace(/r:link="[^"]*"/, `r:embed="${rId}"`)
  else tag = tag.replace(/<a:blip\b/, `<a:blip r:embed="${rId}"`)
  return (
    (xml.slice(0, blip.index) + tag + xml.slice(blip.index + blip[0].length))
      .replace(/<a:srcRect\b[^>]*\/>/, '')

      .replace(/<a:fillRect\b[^>]+\/>/, '<a:fillRect/>')

      .replace(/<a:ext\b[^>]*>\s*<\w+:svgBlip\b[\s\S]*?<\/a:ext>/, '')
      .replace(/<a:extLst>\s*<\/a:extLst>/, '')
  )
}
