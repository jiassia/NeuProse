import type { DocDefaults, ParsedDocFull, StyleDisplay } from '@neuprose/docx-engine'
import {
  EMPTY_EA_THEME_FONT,
  isEastAsianLangTag,
  themeLangEaSlotFont,
} from '@neuprose/docx-engine'
import { isEaLayoutFace, isKoreanLayoutFace } from '../line-metrics'
import { isEastAsianFaceName, isJapaneseFaceName, isKoreanFaceName } from './face-info'

export interface BodyFaces {

  normal: StyleDisplay | undefined
  dd: DocDefaults | undefined

  normalEa: string | null

  normalEaDistinct: string | null

  normalEaSlotEmpty: boolean

  ddEa: string | null
  ddEaSlotEmpty: boolean
  ddEaFromLang: boolean
  ddEaThemeSlot: boolean

  ddThemeLangFace: string | null

  themeMinorLatin: string | null
}

export interface DocumentTextContext {
  body: BodyFaces

  bodyEaFace: BodyEastAsianFace

  eastAsianLang: boolean

  bodyAscii: string | null

  bodyEa: string | null

  bodyEaSlot: string | null

  latinViaEaSlot: boolean

  balancedSpaces: boolean
}

function defaultParaDisplay(parsed: ParsedDocFull): StyleDisplay | undefined {
  for (const info of parsed.styles.values()) {
    if (info.isDefault && info.type === 'paragraph' && info.display) return info.display
  }
  return undefined
}

function bodyFaces(parsed: ParsedDocFull): BodyFaces {
  const normal = defaultParaDisplay(parsed)
  const dd = parsed.docDefaults
  const normalEa =
    normal?.eastAsiaFont ??
    (normal?.font && normal.font !== normal.fontAscii ? normal.font : null) ??
    null
  return {
    normal,
    dd,
    normalEa,
    normalEaDistinct: normal?.font && normal.font !== normal.fontAscii ? normal.font : null,
    normalEaSlotEmpty: !!normal?.eaSlotEmpty,
    ddEa: dd?.eastAsiaFont ?? null,
    ddEaSlotEmpty: !!dd?.eaSlotEmpty,
    ddEaFromLang: !!dd?.eaFromLang,
    ddEaThemeSlot: !!dd?.eaThemeSlot,
    ddThemeLangFace:
      !dd?.eastAsiaFont && dd?.eaThemeSlot && parsed.themeFonts
        ? (themeLangEaSlotFont(parsed.themeFonts, 'minorEastAsia') ?? null)
        : null,
    themeMinorLatin: parsed.themeFonts?.minor ?? null,
  }
}

const cache = new WeakMap<object, DocumentTextContext>()

export function documentTextContext(parsed: ParsedDocFull): DocumentTextContext {
  let ctx = cache.get(parsed)
  if (ctx) return ctx
  const body = bodyFaces(parsed)
  const bodyEaFace = resolveBodyEastAsianFace(body, parsed)
  const bodyEa = bodyEaFace.face
  const balance = parsed.balanceDbcsSpacing === true
  ctx = {
    body,
    bodyEaFace,
    bodyEaSlot: body.normal?.eastAsiaFont ?? body.normalEaDistinct ?? body.ddEa,
    eastAsianLang: isEastAsianLangTag(parsed.docDefaults?.lang),
    bodyAscii: body.normal?.fontAscii ?? body.dd?.asciiFont ?? body.normal?.font ?? null,
    bodyEa,
    latinViaEaSlot: isEastAsianLangTag(parsed.docDefaults?.lang),
    balancedSpaces: balance && (parsed.useFELayout === true || bodyEaFace.declared),
  }
  cache.set(parsed, ctx)
  return ctx
}

export interface BodyEastAsianFace {

  face: string

  hangulFace: string
  source: 'normal' | 'docDefaults' | 'emptySlot' | 'latinSlot' | 'none'

  declared: boolean
}

const SIMSUN = 'SimSun'
const BATANG = 'Batang'
const MALGUN = 'Malgun Gothic'

function hangulFallback(face: string): string {
  if (isKoreanFaceName(face) || isKoreanLayoutFace(face)) return face
  if (/yu (gothic|mincho)|yugoth|\u6e38/i.test(face.normalize('NFKC'))) return BATANG
  return isJapaneseFaceName(face) ? MALGUN : BATANG
}

function emptySlotFace(parsed: ParsedDocFull): string {
  const theme = parsed.themeFonts
  const fromLang = theme ? themeLangEaSlotFont(theme, 'minorEastAsia') : undefined
  if (fromLang) return fromLang

  return /^zh/i.test(theme?.eaLang ?? '') ? EMPTY_EA_THEME_FONT : SIMSUN
}

function resolveBodyEastAsianFace(body: BodyFaces, parsed: ParsedDocFull): BodyEastAsianFace {
  const done = (face: string, source: BodyEastAsianFace['source'], declared: boolean) => ({
    face,
    hangulFace: hangulFallback(face),
    source,
    declared,
  })

  if (body.normal) {
    if (body.normalEaSlotEmpty) return done(emptySlotFace(parsed), 'emptySlot', false)

    const slot = body.normal.eastAsiaFont ?? body.normalEaDistinct
    if (slot) {
      if (isEastAsianFaceName(slot) || isEaLayoutFace(slot)) return done(slot, 'normal', true)
      return { face: SIMSUN, hangulFace: BATANG, source: 'latinSlot', declared: false }
    }

    const shared = body.normal.font
    if (
      shared &&
      shared === body.normal.fontAscii &&
      (isEastAsianFaceName(shared) || isEaLayoutFace(shared))
    )
      return done(shared, 'normal', true)
  }

  if (body.ddEaSlotEmpty || (body.ddEaThemeSlot && !body.ddEa))
    return done(emptySlotFace(parsed), 'emptySlot', false)
  if (body.ddEa) {
    if (isEastAsianFaceName(body.ddEa) || isEaLayoutFace(body.ddEa))
      return done(body.ddEa, 'docDefaults', true)
    return { face: SIMSUN, hangulFace: BATANG, source: 'latinSlot', declared: false }
  }
  return { face: SIMSUN, hangulFace: BATANG, source: 'none', declared: false }
}

export function eaFaceForCjkFactor(ctx: DocumentTextContext): string {
  return ctx.bodyEaFace.face
}

export function eaFaceForAutospace(ctx: DocumentTextContext): string | null {
  const { body } = ctx
  const normalEa =
    body.normal?.font &&
    !body.normalEaSlotEmpty &&
    (body.normalEaDistinct || isKoreanFaceName(body.normal.font))
      ? body.normal.font
      : null
  const ddDeclared = body.ddEa && !body.ddEaSlotEmpty && !body.ddEaFromLang ? body.ddEa : null
  return ddDeclared ?? (body.ddEaThemeSlot ? null : normalEa)
}

export function eaFaceForKrFactor(ctx: DocumentTextContext): string {
  return ctx.bodyEaFace.hangulFace
}

export function eaFaceForGridStrut(ctx: DocumentTextContext): string | undefined {
  const { bodyEaFace, body } = ctx
  if (bodyEaFace.declared) return bodyEaFace.face
  if (bodyEaFace.source === 'emptySlot' && body.ddEaFromLang && body.ddEa) return body.ddEa
  return undefined
}
