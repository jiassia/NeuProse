import type { HeaderFooter, HfPartInfo, ParsedDocFull } from '@neuprose/docx-engine'

export type HfVariantKey = 'headerFirst' | 'footerFirst' | 'headerEven' | 'footerEven'
export type HfVariantsState = Record<HfVariantKey, HeaderFooter | null>
export type HfView = 'default' | 'first' | 'even'

export const EMPTY_HF_VARIANTS: HfVariantsState = {
  headerFirst: null,
  footerFirst: null,
  headerEven: null,
  footerEven: null,
}

export interface DocState {
  parsed: ParsedDocFull

  filePath: string | null
  fileName: string
  hash: string

  isBlank?: boolean

  encrypted?: boolean
  sourcePreview?: true
  evidenceOpen?: true
}

export function openedFileStartsDirty(result: { recovered?: boolean }): boolean {
  return result.recovered === true
}

export interface PendingNumbering {
  newDefs: Array<{
    numId: string
    kind: 'bullet' | 'ordered'
    levels?: import('@neuprose/docx-engine').CustomNumberingLevel[]
  }>
  restartNums: Array<{
    numId: string
    abstractNumId: string
    startOverrides: Record<number, number>
  }>

  levelEdits: Array<{
    abstractNumId: string
    ilvl: number
    level: import('@neuprose/docx-engine').CustomNumberingLevel
  }>

  picBullets: Array<{ id: number; base64: string; mime: 'image/png' | 'image/jpeg' | 'image/gif' }>
}

export const EMPTY_PENDING_NUMBERING: PendingNumbering = {
  newDefs: [],
  restartNums: [],
  levelEdits: [],
  picBullets: [],
}

export function pendingNumberingDirty(p: PendingNumbering): boolean {
  return (
    p.newDefs.length > 0 ||
    p.restartNums.length > 0 ||
    p.levelEdits.length > 0 ||
    p.picBullets.length > 0
  )
}

export function hfFromPart(part: HfPartInfo | null | undefined): HeaderFooter | null {

  if (
    !part ||
    (!part.text && !part.hasPageNumber && part.paras.length === 0 && !part.images?.length)
  )
    return null
  return {
    text: part.text,
    pageNumber: part.hasPageNumber,
    paras: part.paras.length > 0 ? part.paras : undefined,
  }
}

export function restingHfAreaVariant(
  kind: 'header' | 'footer',
  opts: { titlePg: boolean; evenOddHf: boolean; pageCount: number; lastPageNo?: number },
): HfView {
  if (kind === 'header') return opts.titlePg ? 'first' : 'default'
  if (opts.titlePg && opts.pageCount <= 1) return 'first'
  if (opts.evenOddHf && (opts.lastPageNo ?? opts.pageCount) % 2 === 0) return 'even'
  return 'default'
}

export function hfVariantsFromParsed(parsed: ParsedDocFull): HfVariantsState {
  return {
    headerFirst: hfFromPart(parsed.headerFirst),
    footerFirst: hfFromPart(parsed.footerFirst),
    headerEven: hfFromPart(parsed.headerEven),
    footerEven: hfFromPart(parsed.footerEven),
  }
}
