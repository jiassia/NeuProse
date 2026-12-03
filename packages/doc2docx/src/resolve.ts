import type {
  CharacterFormatting,
  CommentMark,
  FormattedParagraph,
  FormattedLink,
  FormattedRun,
  FormattingRead,
  FormattingSource,
  NoteMark,
  ParagraphContext,
  ParagraphFormatting,
} from './formatting'
import {
  applyCharacterGrpprl,
  applyParagraphGrpprl,
  characterFormattingOf,
  readFormattingDetailed,
} from './formatting'
import { fontNamesFor, parseFontTable } from './fonts'
import { iterateSprms, readSprmU16 } from './sprm'
import { parseStsh, type Style, type StyleSheet } from './styles'
import { createWordControlMapper } from './text'

export const DEFAULT_PARAGRAPH_STYLE_ISTD = 0

export const DEFAULT_CHARACTER_STYLE_ISTD = 10
const SPRM_C_ISTD = 0x4a30
const STI_HYPERLINK = 85
const STI_FOLLOWED_HYPERLINK = 87
const NO_SPRMS = new Uint8Array(0)

interface Resolver {
  styles: StyleSheet
  context: ParagraphContext
  warn: (message: string) => void
}

function warnOnce(warnings: string[]): (message: string) => void {
  const seen = new Set<string>()
  return (message) => {
    if (seen.has(message)) return
    seen.add(message)
    warnings.push(message)
  }
}

function styleChain(
  styles: StyleSheet,
  istd: number,
  warn: (message: string) => void,
  what: string,
): Style[] {
  const chain: Style[] = []
  const seen = new Set<number>()
  let current: number | undefined = istd
  while (current !== undefined) {
    if (seen.has(current)) {
      warn(
        `${what} style chain contains a cycle at style index ${current}; the remaining base styles were ignored`,
      )
      break
    }
    seen.add(current)
    const style = styles.styles.get(current)
    if (!style) {
      warn(
        `${what} refers to style index ${current}, which is not in the stylesheet; it was ignored`,
      )
      break
    }
    chain.unshift(style)
    current = style.basedOn
  }
  return chain
}

function characterStyleIndex(sprms: Uint8Array): number | undefined {
  let istd: number | undefined
  for (const sprm of iterateSprms(sprms))
    if (sprm.opcode === SPRM_C_ISTD) {
      const value = readSprmU16(sprm.operand)
      if (value !== undefined) istd = value
    }
  return istd
}

function resolveParagraphFormatting(
  istd: number,
  sprms: Uint8Array,
  paragraphStyles: Style[],
  resolver: Resolver,
): ParagraphFormatting {
  const formatting: ParagraphFormatting = {}
  for (const style of paragraphStyles)
    applyParagraphGrpprl(formatting, style.papxSprms, resolver.context, 'inherit')
  applyParagraphGrpprl(formatting, sprms, resolver.context, 'inherit')
  formatting.styleIndex = istd
  return formatting
}

function suppressedTocStyle(styles: StyleSheet, istd: number, inTocLink: boolean): boolean {
  if (!inTocLink) return false
  const sti = styles.styles.get(istd)?.sti
  return sti === STI_HYPERLINK || sti === STI_FOLLOWED_HYPERLINK
}

function resolveCharacterFormatting(
  sprms: Uint8Array,
  paragraphStyles: Style[],
  resolver: Resolver,
  inTocLink = false,
): CharacterFormatting {
  const formatting: CharacterFormatting = {}
  for (const style of paragraphStyles) applyCharacterGrpprl(formatting, style.chpxSprms, 'inherit')
  const defaultCharacterStyle = resolver.styles.styles.get(DEFAULT_CHARACTER_STYLE_ISTD)
  if (defaultCharacterStyle) {
    for (const style of styleChain(
      resolver.styles,
      DEFAULT_CHARACTER_STYLE_ISTD,
      resolver.warn,
      'the default character style',
    ))
      applyCharacterGrpprl(formatting, style.chpxSprms, 'inherit')
  }
  const characterIstd = characterStyleIndex(sprms)
  if (
    characterIstd !== undefined &&
    !suppressedTocStyle(resolver.styles, characterIstd, inTocLink)
  ) {
    for (const style of styleChain(
      resolver.styles,
      characterIstd,
      resolver.warn,
      'a run character style',
    ))
      applyCharacterGrpprl(formatting, style.chpxSprms, 'inherit')
  }
  applyCharacterGrpprl(formatting, sprms, 'inherit')
  if (resolver.styles.fonts) {
    const names = fontNamesFor(resolver.styles.fonts, {
      ascii: formatting.ftcAscii,
      hAnsi: formatting.ftcHAnsi,
      eastAsia: formatting.ftcEastAsia,
      cs: formatting.ftcBi,
    })
    if (names) formatting.fontNames = names
  }
  return formatting
}

export function readStyleSheet(
  source: FormattingSource,
  warnings: string[] = [],
): StyleSheet | undefined {
  if (source.fib.lcbStshf === 0) return undefined
  const styles = parseStsh(source.table, source.fib.fcStshf, source.fib.lcbStshf)
  const names = parseFontTable(source.fib, source.table, warnings)
  if (names.length > 0) styles.fonts = { names, defaults: styles.defaultFonts }
  return styles
}

function buildResolvedRuns(
  paragraph: FormattedParagraph,
  read: FormattingRead,
  paragraphStyles: Style[],
  resolver: Resolver,
  rawText: string,
): FormattedRun[] {
  const boundaries = new Set<number>([paragraph.startCp, paragraph.endCp])
  for (const run of read.characterRuns) {
    if (run.cpEnd <= paragraph.startCp || run.cpStart >= paragraph.endCp) continue
    boundaries.add(Math.max(run.cpStart, paragraph.startCp))
    boundaries.add(Math.min(run.cpEnd, paragraph.endCp))
  }
  const points = [...boundaries].sort((left, right) => left - right)
  const mapper = createWordControlMapper()
  const runs: FormattedRun[] = []
  for (let index = 0; index + 1 < points.length; index++) {
    const segmentStart = points[index]!
    const segmentEnd = points[index + 1]!
    if (segmentEnd <= segmentStart) continue
    const covering = read.characterRuns.find(
      (run) => run.cpStart <= segmentStart && run.cpEnd >= segmentEnd,
    )
    const formatting = resolveCharacterFormatting(
      covering?.sprms ?? NO_SPRMS,
      paragraphStyles,
      resolver,
    )
    const text = mapper.map(rawText.slice(segmentStart, segmentEnd))
    if (text === '') continue
    const previous = runs[runs.length - 1]
    if (previous && JSON.stringify(previous.formatting) === JSON.stringify(formatting))
      previous.text += text
    else runs.push({ text, formatting })
  }
  return runs
}

export interface FormattedLinkRange {
  startCp: number
  endCp: number
  href: string
  tooltip?: string
  inToc?: boolean
}

export interface FormattedFieldRange {
  startCp: number
  endCp: number
  instruction: string
}

export interface CommentMarkAt extends CommentMark {
  cp: number
}

export interface ParagraphRunRequest {
  startCp: number
  endCp: number

  styleIstd: number

  papxSprms: Uint8Array
}

function runsForRange(
  read: FormattingRead,
  startCp: number,
  endCp: number,
  formattingOf: (
    covering: FormattingRead['characterRuns'][number] | undefined,
    inTocLink?: boolean,
  ) => CharacterFormatting,
  rawText: string,
  linkRanges: FormattedLinkRange[] = [],
  fieldRanges: FormattedFieldRange[] = [],
  noteMarks: NoteMark[] = [],
  commentMarks: CommentMarkAt[] = [],
  pictureCps: number[] = [],
): FormattedRun[] {
  const boundaries = new Set<number>([startCp, endCp])
  for (const run of read.characterRuns) {
    if (run.cpEnd <= startCp || run.cpStart >= endCp) continue
    boundaries.add(Math.max(run.cpStart, startCp))
    boundaries.add(Math.min(run.cpEnd, endCp))
  }
  for (const range of [...linkRanges, ...fieldRanges]) {
    if (range.endCp <= startCp || range.startCp >= endCp) continue
    boundaries.add(Math.max(range.startCp, startCp))
    boundaries.add(Math.min(range.endCp, endCp))
  }

  for (const mark of noteMarks) {
    if (mark.cp < startCp || mark.cp >= endCp) continue
    boundaries.add(mark.cp)
    boundaries.add(mark.cp + 1)
  }
  for (const mark of commentMarks)
    if (mark.cp >= startCp && mark.cp <= endCp) boundaries.add(mark.cp)
  for (const cp of pictureCps) {
    if (cp < startCp || cp >= endCp) continue
    boundaries.add(cp)
    boundaries.add(cp + 1)
  }
  const points = [...boundaries].sort((left, right) => left - right)
  const mapper = createWordControlMapper()
  const runs: FormattedRun[] = []

  const emptyFieldAt = (cp: number): void => {
    for (const range of fieldRanges) {
      if (range.startCp !== cp || range.endCp !== cp) continue
      const covering = read.characterRuns.find((run) => run.cpStart <= cp && run.cpEnd > cp)
      runs.push({ text: '', formatting: formattingOf(covering), field: range.instruction })
    }
  }

  const commentMarksAt = (cp: number): void => {
    const marks = commentMarks.filter((mark) => mark.cp === cp)
    if (marks.length === 0) return
    const order = { end: 0, reference: 1, start: 2 }
    const covering = read.characterRuns.find((run) => run.cpStart <= cp && run.cpEnd > cp)
    runs.push({
      text: '',
      formatting: formattingOf(covering),
      commentMarks: marks
        .sort((left, right) => order[left.kind] - order[right.kind] || left.id - right.id)
        .map(({ kind, id }) => ({ kind, id })),
    })
  }
  for (let index = 0; index + 1 < points.length; index++) {
    const segmentStart = points[index]!
    const segmentEnd = points[index + 1]!
    emptyFieldAt(segmentStart)
    commentMarksAt(segmentStart)
    if (segmentEnd <= segmentStart) continue
    const covering = read.characterRuns.find(
      (run) => run.cpStart <= segmentStart && run.cpEnd >= segmentEnd,
    )
    const link = linkRanges.find(
      (range) => range.startCp <= segmentStart && range.endCp >= segmentEnd,
    )
    const formatting = formattingOf(covering, link?.inToc)
    const formattedLink: FormattedLink | undefined = link
      ? {
          href: link.href,
          ...(link.tooltip ? { tooltip: link.tooltip } : {}),
          ...(link.inToc ? { plain: true } : {}),
        }
      : undefined
    const field = fieldRanges.find(
      (range) => range.startCp <= segmentStart && range.endCp >= segmentEnd,
    )
    const text = mapper.map(rawText.slice(segmentStart, segmentEnd))
    const note = noteMarks.find((mark) => mark.cp === segmentStart)
    if (note) {
      runs.push({ text: note.custom ? text : '', formatting, note })
      continue
    }
    if (pictureCps.includes(segmentStart)) {
      runs.push({ text: '', formatting, pictureCp: segmentStart })
      continue
    }
    if (text === '') continue
    const previous = runs[runs.length - 1]
    if (
      previous &&
      !previous.note &&
      previous.commentMarks === undefined &&
      previous.pictureCp === undefined &&
      JSON.stringify(previous.formatting) === JSON.stringify(formatting) &&
      JSON.stringify(previous.link ?? null) === JSON.stringify(formattedLink ?? null) &&
      previous.field === field?.instruction
    )
      previous.text += text
    else
      runs.push({
        text,
        formatting,
        ...(formattedLink ? { link: formattedLink } : {}),
        ...(field ? { field: field.instruction } : {}),
      })
  }
  emptyFieldAt(endCp)
  commentMarksAt(endCp)
  return runs
}

export function resolveParagraphMarkFormatting(
  read: FormattingRead,
  source: FormattingSource,
  styles: StyleSheet | undefined,
  request: ParagraphRunRequest,
  warnings: string[] = [],
): CharacterFormatting | undefined {
  const covering = read.characterRuns.find(
    (run) => run.cpStart <= request.endCp && run.cpEnd > request.endCp,
  )
  if (!covering) return undefined
  if (!styles) return characterFormattingOf(covering.sprms)
  const resolver: Resolver = { styles, context: { source, warnings }, warn: warnOnce(warnings) }
  const paragraphStyles = styleChain(
    styles,
    request.styleIstd,
    resolver.warn,
    `the paragraph style (index ${request.styleIstd})`,
  )
  return resolveCharacterFormatting(covering.sprms, paragraphStyles, resolver)
}

export function resolveParagraphFormattingFor(
  source: FormattingSource,
  styles: StyleSheet | undefined,
  request: ParagraphRunRequest,
  warnings: string[] = [],
): ParagraphFormatting {
  if (!styles) {
    const formatting: ParagraphFormatting = {}
    applyParagraphGrpprl(formatting, request.papxSprms, { source, warnings }, 'inherit')
    formatting.styleIndex = request.styleIstd
    return formatting
  }
  const resolver: Resolver = { styles, context: { source, warnings }, warn: warnOnce(warnings) }
  const paragraphStyles = styleChain(
    styles,
    request.styleIstd,
    resolver.warn,
    `the paragraph style (index ${request.styleIstd})`,
  )
  const formatting: ParagraphFormatting = {}
  for (const style of paragraphStyles)
    applyParagraphGrpprl(formatting, style.papxSprms, resolver.context, 'inherit')
  applyParagraphGrpprl(formatting, request.papxSprms, resolver.context, 'inherit')
  formatting.styleIndex = request.styleIstd
  return formatting
}

export function resolveRunsForRange(
  read: FormattingRead,
  source: FormattingSource,
  styles: StyleSheet | undefined,
  request: ParagraphRunRequest,
  warnings: string[] = [],
  linkRanges: FormattedLinkRange[] = [],
  fieldRanges: FormattedFieldRange[] = [],
  noteMarks: NoteMark[] = [],
  commentMarks: CommentMarkAt[] = [],
  pictureCps: number[] = [],
): FormattedRun[] {
  if (!styles) {
    return runsForRange(
      read,
      request.startCp,
      request.endCp,
      (covering) => characterFormattingOf(covering?.sprms ?? NO_SPRMS),
      source.rawText,
      linkRanges,
      fieldRanges,
      noteMarks,
      commentMarks,
      pictureCps,
    )
  }
  const resolver: Resolver = { styles, context: { source, warnings }, warn: warnOnce(warnings) }
  const paragraphStyles = styleChain(
    styles,
    request.styleIstd,
    resolver.warn,
    `the paragraph style (index ${request.styleIstd})`,
  )
  return runsForRange(
    read,
    request.startCp,
    request.endCp,
    (covering, inTocLink) =>
      resolveCharacterFormatting(
        covering?.sprms ?? NO_SPRMS,
        paragraphStyles,
        resolver,
        inTocLink === true,
      ),
    source.rawText,
    linkRanges,
    fieldRanges,
    noteMarks,
    commentMarks,
    pictureCps,
  )
}

export function noteMarksWithin(marks: NoteMark[], startCp: number, endCp: number): NoteMark[] {
  return marks.filter((mark) => mark.cp >= startCp && mark.cp < endCp)
}

export function commentMarksWithin(
  marks: CommentMarkAt[],
  startCp: number,
  endCp: number,
): CommentMarkAt[] {
  return marks.filter((mark) => mark.cp >= startCp && mark.cp <= endCp)
}

export function fieldRangesWithin(
  fields: Array<{ startCp: number; endCp: number; instruction: string }>,
  startCp: number,
  endCp: number,
): FormattedFieldRange[] {
  return fields
    .filter(
      (field) =>
        (field.endCp > startCp && field.startCp < endCp) ||
        (field.startCp === field.endCp && field.startCp >= startCp && field.startCp <= endCp),
    )
    .map((field) => ({
      startCp: Math.max(field.startCp, startCp),
      endCp: Math.min(field.endCp, endCp),
      instruction: field.instruction,
    }))
}

export function resolveFormatting(
  read: FormattingRead,
  source: FormattingSource,
  styles: StyleSheet,
  warnings: string[] = [],
): FormattedParagraph[] {
  const resolver: Resolver = { styles, context: { source, warnings }, warn: warnOnce(warnings) }
  return read.paragraphs.map((paragraph, index) => {
    const raw = read.paragraphSprms[index] ?? {
      istd: DEFAULT_PARAGRAPH_STYLE_ISTD,
      sprms: NO_SPRMS,
    }
    const paragraphStyles = styleChain(
      styles,
      raw.istd,
      resolver.warn,
      `the paragraph style (index ${raw.istd})`,
    )
    return {
      startCp: paragraph.startCp,
      endCp: paragraph.endCp,
      text: paragraph.text,
      formatting: resolveParagraphFormatting(raw.istd, raw.sprms, paragraphStyles, resolver),
      runs: buildResolvedRuns(paragraph, read, paragraphStyles, resolver, source.rawText),
      ...markFormattingEntry(
        resolveParagraphMarkFormatting(read, source, styles, {
          startCp: paragraph.startCp,
          endCp: paragraph.endCp,
          styleIstd: raw.istd,
          papxSprms: raw.sprms,
        }),
      ),
    }
  })
}

export function markFormattingEntry(mark: CharacterFormatting | undefined): {
  markFormatting?: CharacterFormatting
} {
  return mark ? { markFormatting: mark } : {}
}

export function readResolvedFormatting(
  source: FormattingSource,
  warnings: string[] = [],
): FormattedParagraph[] {
  const read = readFormattingDetailed(source, warnings)

  const styles = readStyleSheet(source, warnings)
  if (!styles) return read.paragraphs
  return resolveFormatting(read, source, styles, warnings)
}
