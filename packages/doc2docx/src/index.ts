import { compatOptionsOf } from './compat'
import { openCompoundFile } from './compound'
import { parseFib, validateFibTableRanges, type FibInfo } from './fib'
import { parseClx, type PieceTable } from './clx'
import {
  decodeWordDocumentRange,
  extractBodyText,
  normalizeSectionMarks,
  textFromRaw,
} from './text'
import { readFormatting, readFormattingDetailed, type FormattedParagraph } from './formatting'
import {
  readResolvedFormatting,
  readStyleSheet,
  resolveFormatting,
  fieldRangesWithin,
  markFormattingEntry,
  resolveParagraphFormattingFor,
  resolveParagraphMarkFormatting,
  resolveRunsForRange,
} from './resolve'
import type { FormattingRead, FormattingSource } from './formatting'
import type { StyleSheet } from './styles'
import { parseSections, sectionMarkCps, type SectionInfo } from './sections'
import { parseHeaderStories, type SectionHeaderFooter, type StoryFormatter } from './headers'
import { parseInlineImages } from './images'
import { parseFloatingPictures, type FloatingPicturesResult } from './drawings'
import { parseTextBoxStories, textBoxDocumentStart } from './textboxes'
import { parseListTables } from './lists'
import { parseFields } from './fields'
import {
  buildLegacyDocBody,
  collectUnitPapx,
  type LegacyDocBody,
  type UnitPapxIndex,
} from './tables'
import { parseNotes, type LegacyDocNotes } from './notes'
import { parseComments, type LegacyComment } from './comments'
import { LegacyDocError } from './errors'
import { parseFontEntries, type FontEntry } from './fonts'

export { LEGACY_DOC_ERROR_CODES, LegacyDocError, isLegacyDocError } from './errors'
export type { LegacyDocErrorCode } from './errors'
export {
  LEGACY_DOC_LIMITS,
  OLE2_HEADER_BYTES,
  OLE2_MAGIC,
  hasOle2Signature,
  openCompoundFile,
  openOle2Container,
} from './compound'
export type {
  CompoundFile,
  CompoundFileLimits,
  Ole2FailureCode,
  Ole2Limits,
  Ole2OpenResult,
  Ole2Streams,
} from './compound'
export {
  FIB_IDENT,
  MAX_SUPPORTED_NFIB,
  MIN_SUPPORTED_NFIB,
  parseFib,
  validateFibTableRanges,
} from './fib'
export type { FibInfo, FibPair } from './fib'
export { parseClx } from './clx'
export type { ParseClxOptions, Piece, PieceTable } from './clx'
export { createWordControlMapper, extractBodyText, mapWordControlChars } from './text'
export type { LegacyDocText, WordControlMapper } from './text'
export { parsePlcBte } from './plcf'
export type { PlcBte } from './plcf'
export { FKP_PAGE_BYTES, readChpxFkp, readPapxFkp } from './fkp'
export type { ChpxRun, PapxEntry } from './fkp'
export {
  SPRM_LONG_PARAGRAPH,
  SPRM_LONG_TABLE,
  iterateSprms,
  readSprmI16,
  readSprmU16,
  readSprmU32,
  readSprmU8,
  sprmOperandSize,
} from './sprm'
export type { Sprm } from './sprm'
export {
  applyCharacterGrpprl,
  applyParagraphGrpprl,
  characterFormattingOf,
  cpOfFc,
  fcOfCp,
  readFormatting,
  readFormattingDetailed,
} from './formatting'
export type {
  CharacterFormatting,
  CharacterIndents,
  FcResolution,
  FormattedParagraph,
  FormattedRun,
  FormattingRead,
  FormattingSource,
  NoteMark,
  ParagraphBorder,
  ParagraphBorderSide,
  ParagraphContext,
  ParagraphFormatting,
  RawCharacterRun,
  RawParagraphSprms,
  TabStop,
  ToggleMode,
  UnderlineKind,
} from './formatting'
export { parseStsh } from './styles'
export type { Style, StyleKind, StyleSheet } from './styles'
export { fontNamesFor, parseFontEntries, parseFontTable } from './fonts'
export type { FontEntry } from './fonts'
export type { DefaultFontIndices, FontNames, FontTable } from './fonts'
export { isBulletLevel, levelTextForWriter, parseListTables } from './lists'
export type { ListDefinition, ListLevel, ListTables } from './lists'
export { parseFields } from './fields'
export type { FieldParseResult, HyperlinkField } from './fields'
export { DEFAULT_SECTION_GEOMETRY, parseSections } from './sections'
export { EMU_PER_TWIP, imageExtentEmu, parseInlineImages } from './images'
export type { ImageBlock, InlineImageResult } from './images'
export { parseFloatingPictures, readBlip } from './drawings'
export type {
  FloatingPicture,
  FloatingPicturesResult,
  FloatingShape,
  FloatingTextBox,
  PictureMedia,
  PictureMediaType,
} from './drawings'
export { parseTextBoxStories, textBoxDocumentStart } from './textboxes'
export type { TextBoxStories, TextBoxStoriesSource, TextBoxStory } from './textboxes'
export type { SectionBreakType, SectionInfo, SectionMargins, SectionSource } from './sections'
export { parseHeaderStories } from './headers'
export { parseNotes } from './notes'
export type { LegacyDocNotes, LegacyNote, NoteKind, NotesSource } from './notes'
export type {
  HeaderFooterResult,
  HeaderFooterStory,
  HeaderStoriesSource,
  SectionHeaderFooter,
  StoryFormatter,
} from './headers'
export {
  DEFAULT_CHARACTER_STYLE_ISTD,
  DEFAULT_PARAGRAPH_STYLE_ISTD,
  readResolvedFormatting,
  readStyleSheet,
  resolveFormatting,
  resolveParagraphFormattingFor,
  resolveRunsForRange,
} from './resolve'
export type { FormattedLinkRange, ParagraphRunRequest } from './resolve'
export { parseComments } from './comments'
export type { CommentsResult, CommentsSource, LegacyComment } from './comments'
export { buildLegacyDocBody, forEachTableCell } from './tables'
export type {
  BodyBlock,
  CellBorders,
  LegacyDocBody,
  TableBorders,
  TableCell,
  TableCellPadding,
  TableModel,
  TableRow,
} from './tables'

export interface LegacyDoc {
  fib: FibInfo
  pieces: PieceTable

  wordDocument: Uint8Array

  table: Uint8Array

  rawText: string

  text: string

  paragraphs: string[]

  stream(name: string): Uint8Array | undefined
}

export function openLegacyDoc(bytes: Uint8Array): LegacyDoc {
  const compound = openCompoundFile(bytes)
  const wordDocument = compound.stream('WordDocument')
  if (!wordDocument)
    throw new LegacyDocError('missing_stream', 'the OLE2 container has no WordDocument stream')
  const fib = parseFib(wordDocument)

  const table = compound.stream(fib.tableStream)
  if (!table)
    throw new LegacyDocError(
      'missing_stream',
      `the header names the ${fib.tableStream} stream (fWhichTblStm) but the container has no such stream`,
    )
  validateFibTableRanges(fib, table.length)
  const pieces = parseClx(table, fib.fcClx, fib.lcbClx, {
    ccpText: fib.ccpText,
    wordDocumentLength: wordDocument.length,
  })
  const body = extractBodyText(wordDocument, pieces, fib.ccpText)
  const normalized = normalizeSectionMarks(body.rawText, sectionMarkCps(fib, table))
  const extracted = normalized === body.rawText ? body : textFromRaw(normalized)
  return {
    fib,
    pieces,
    wordDocument,
    table,
    ...extracted,
    stream: (name) => compound.stream(name),
  }
}

export function readLegacyDocText(bytes: Uint8Array): { text: string; paragraphs: string[] } {
  const doc = openLegacyDoc(bytes)
  return { text: doc.text, paragraphs: doc.paragraphs }
}

export interface LegacyDocModel {
  fib: FibInfo
  text: string
  paragraphs: FormattedParagraph[]

  warnings: string[]
}

export function readLegacyDocModel(bytes: Uint8Array): LegacyDocModel {
  const doc = openLegacyDoc(bytes)
  const warnings: string[] = []
  const paragraphs = readFormatting(doc, warnings)
  return { fib: doc.fib, text: doc.text, paragraphs, warnings }
}

export function readResolvedLegacyDocModel(bytes: Uint8Array): LegacyDocModel {
  const doc = openLegacyDoc(bytes)
  const warnings: string[] = []
  const paragraphs = readResolvedFormatting(doc, warnings)
  return { fib: doc.fib, text: doc.text, paragraphs, warnings }
}

export interface LegacyDocLayout {
  sections: SectionInfo[]

  headerFooter: SectionHeaderFooter[]

  defaultTabStopTwips?: number

  fonts?: FontEntry[]

  compatOptions?: string[]

  warnings: string[]
}

const DOP_DXA_TAB = 10

function dopOf(doc: LegacyDoc): Uint8Array | undefined {
  const { fcDop, lcbDop } = doc.fib
  if (lcbDop <= 0 || fcDop + lcbDop > doc.table.length) return undefined
  return doc.table.subarray(fcDop, fcDop + lcbDop)
}

function defaultTabStopOf(doc: LegacyDoc): number | undefined {
  const { fcDop, lcbDop } = doc.fib
  if (lcbDop < DOP_DXA_TAB + 2 || fcDop + DOP_DXA_TAB + 2 > doc.table.length) return undefined
  const value = doc.table[fcDop + DOP_DXA_TAB]! | (doc.table[fcDop + DOP_DXA_TAB + 1]! << 8)
  return value > 0 && value <= 31680 ? value : undefined
}

function wholeTextSource(doc: LegacyDoc): FormattingSource {
  const total = doc.pieces.cps.at(-1) ?? 0
  return {
    ...doc,
    fib: { ...doc.fib, ccpText: total },
    rawText: decodeWordDocumentRange(doc.wordDocument, doc.pieces, 0, total),
  }
}

function storyFormatter(source: FormattingSource, styles: StyleSheet | undefined): StoryFormatter {
  const read = readFormattingDetailed(source, [])
  const allFields = parseFields(source.rawText)
  const fields = allFields.simpleFields
  let papx: UnitPapxIndex | undefined
  return {
    blocks(startCp, endCp, drawings, images) {
      papx ??= collectUnitPapx(source, [])
      const body = buildLegacyDocBody(source, read, {
        styles,
        images,
        drawings,

        fields: { ...allFields, hyperlinks: [] },
        range: { startCp, endCp },
        papx,
      })
      return { blocks: body.blocks, warnings: body.warnings }
    },
    paragraphs(startCp, endCp, noteMarks = []) {
      const out: FormattedParagraph[] = []
      read.paragraphs.forEach((paragraph, index) => {
        if (paragraph.startCp < startCp || paragraph.endCp > endCp) return
        const raw = read.paragraphSprms[index]!
        const request = {
          startCp: paragraph.startCp,
          endCp: paragraph.endCp,
          styleIstd: raw.istd,
          papxSprms: raw.sprms,
        }
        out.push({
          startCp: paragraph.startCp,
          endCp: paragraph.endCp,
          text: paragraph.text,
          formatting: resolveParagraphFormattingFor(source, styles, request),
          runs: resolveRunsForRange(
            read,
            source,
            styles,
            request,
            [],
            [],
            fieldRangesWithin(fields, paragraph.startCp, paragraph.endCp),
            noteMarks,
          ),
          ...markFormattingEntry(resolveParagraphMarkFormatting(read, source, styles, request)),
        })
      })
      return out
    },
  }
}

function commentsOf(
  doc: LegacyDoc,
  formatter: StoryFormatter | undefined,
): {
  comments: LegacyComment[]
  warnings: string[]
} {
  if (doc.fib.ccpAtn === 0 && doc.fib.lcbPlcfandRef === 0) return { comments: [], warnings: [] }
  return parseComments(doc, formatter)
}

interface Stories {
  source?: FormattingSource
  formatter?: StoryFormatter
  drawings: FloatingPicturesResult
  warnings: string[]
}

function readStories(doc: LegacyDoc, styles: StyleSheet | undefined): Stories {
  const { fib } = doc
  if (fib.ccpHdd + fib.ccpFtn + fib.ccpEdn + fib.ccpAtn + fib.ccpTxbx + fib.ccpHdrTxbx === 0)
    return { drawings: parseFloatingPictures(doc), warnings: [] }
  const source = wholeTextSource(doc)
  const formatter = storyFormatter(source, styles)
  const warnings: string[] = []
  const imagesIn = (startCp: number, length: number) => {
    if (length === 0) return []
    const result = parseInlineImages(source, { startCp, endCp: startCp + length })
    warnings.push(...result.warnings)
    return result.images.map((image) => ({ ...image, cp: image.cp - startCp }))
  }
  const textBoxStart = textBoxDocumentStart(fib)
  const textBoxes = parseTextBoxStories(doc, formatter, {
    body: imagesIn(textBoxStart, fib.ccpTxbx),
    header: imagesIn(textBoxStart + fib.ccpTxbx, fib.ccpHdrTxbx),
  })
  return { source, formatter, drawings: parseFloatingPictures(doc, textBoxes), warnings }
}

function layoutOf(doc: LegacyDoc, stories: Stories): LegacyDocLayout {
  const sections = parseSections(doc)
  const headerStart = doc.fib.ccpText + doc.fib.ccpFtn
  const images =
    stories.source && doc.fib.ccpHdd > 0
      ? parseInlineImages(stories.source, {
          startCp: headerStart,
          endCp: headerStart + doc.fib.ccpHdd,
        })
      : undefined
  const headerFooter = parseHeaderStories(
    doc,
    sections,
    stories.formatter,
    stories.drawings.header,
    images?.images.map((image) => ({ ...image, cp: image.cp - headerStart })),
  )
  const defaultTabStopTwips = defaultTabStopOf(doc)
  const fontWarnings: string[] = []
  const fonts = parseFontEntries(doc.fib, doc.table, fontWarnings)
  return {
    sections,
    headerFooter: headerFooter.stories,
    ...(defaultTabStopTwips !== undefined ? { defaultTabStopTwips } : {}),
    ...(fonts.length > 0 ? { fonts } : {}),
    compatOptions: compatOptionsOf(dopOf(doc)),
    warnings: [
      ...sections.flatMap((section) => section.warnings),
      ...headerFooter.warnings,
      ...(images?.warnings ?? []),
      ...stories.warnings,
      ...fontWarnings,
    ],
  }
}

function bodyOf(
  doc: LegacyDoc,
  read: FormattingRead,
  styles: StyleSheet | undefined,
  warnings: string[],
  stories: Stories,
): LegacyDocBody {
  const images = parseInlineImages(doc)
  const lists = parseListTables(doc.fib, doc.table)
  const fields = parseFields(doc.rawText)
  const notes: LegacyDocNotes = parseNotes(doc, stories.formatter)
  const comments = commentsOf(doc, stories.formatter)
  const body = buildLegacyDocBody(doc, read, {
    styles,
    images: images.images,
    lists,
    fields,
    drawings: stories.drawings.body,
    noteMarks: notes.marks,
    comments: comments.comments,
  })
  return {
    blocks: body.blocks,
    warnings: [
      ...new Set([
        ...warnings,
        ...body.warnings,
        ...images.warnings,
        ...lists.warnings,
        ...fields.warnings,
        ...stories.drawings.warnings,
        ...stories.warnings,
        ...notes.warnings,
        ...comments.warnings,
      ]),
    ],
    ...(body.lists ? { lists: body.lists } : {}),
    ...(notes.footnotes.length + notes.endnotes.length > 0 ? { notes } : {}),
    ...(body.comments ? { comments: body.comments } : {}),
  }
}

export function readLegacyDocBody(bytes: Uint8Array): LegacyDocBody {
  const doc = openLegacyDoc(bytes)
  const warnings: string[] = []
  const read = readFormattingDetailed(doc, warnings)
  const styles = readStyleSheet(doc, warnings)
  return bodyOf(doc, read, styles, warnings, readStories(doc, styles))
}

export function readLegacyDocLayout(bytes: Uint8Array): LegacyDocLayout {
  const doc = openLegacyDoc(bytes)
  return layoutOf(doc, readStories(doc, readStyleSheet(doc, [])))
}

export interface LegacyDocRead {
  model: LegacyDocModel
  layout: LegacyDocLayout
  body: LegacyDocBody

  stylesResolved: boolean
}

export function readLegacyDoc(bytes: Uint8Array): LegacyDocRead {
  const doc = openLegacyDoc(bytes)
  const warnings: string[] = []
  const read = readFormattingDetailed(doc, warnings)
  const styles = readStyleSheet(doc, warnings)
  const paragraphs = styles ? resolveFormatting(read, doc, styles, warnings) : read.paragraphs
  const model: LegacyDocModel = { fib: doc.fib, text: doc.text, paragraphs, warnings }
  const stories = readStories(doc, styles)
  return {
    model,
    layout: layoutOf(doc, stories),
    body: bodyOf(doc, read, styles, [], stories),
    stylesResolved: styles !== undefined,
  }
}

export {
  conversionWarnings,
  convertLegacyDocToDocx,
  generateBodyBlocksXml,
  generateBodyParagraphsXml,
  generateTableXml,
  toDocxRun,
  toParaFormat,
  writeLegacyDocx,
} from './docx-writer'
