import type { StyleDisplay } from '@neuprose/docx-engine'
import type { ListNumberingStorage } from '../editor/extensions'
import {
  cssCsFontFamily,
  cssFontFamily,
  cssRunFontFamily,
  cutAdjustedAlias,
  isEaLayoutFace,
  lineHeightFactor,
  runSlotFaces,
  wordSlotFaces,
} from '../line-metrics'

export type FaceOf = (styleId: unknown) => string | null

export function inheritedEaFamily(
  styleId: unknown,
  storage: ListNumberingStorage | undefined,
): string | null {
  if (!storage) return null
  const ownEa = (d: StyleDisplay | undefined): string | null =>
    d?.font && !d.eaSlotEmpty && (d.font !== d.fontAscii || isEaLayoutFace(d.font)) ? d.font : null
  let id = typeof styleId === 'string' ? styleId : null
  for (let hops = 0; id && hops < 32; hops++) {
    const info = storage.styles?.get(id)
    const fam = ownEa(info?.display)
    if (fam) return fam
    id = info?.basedOn ?? null
  }
  for (const info of storage.styles?.values() ?? []) {
    if (info.isDefault && info.type === 'paragraph') {
      const fam = ownEa(info.display)
      if (fam) return fam
      break
    }
  }
  const dd = storage.docDefaults
  return dd?.eastAsiaFont && !dd.eaSlotEmpty ? dd.eastAsiaFont : null
}

export function inheritedAsciiFamily(
  styleId: unknown,
  storage: ListNumberingStorage | undefined,
): string | null {
  if (!storage) return null
  const own = (d: StyleDisplay | undefined): string | null => d?.fontAscii ?? d?.font ?? null
  let id = typeof styleId === 'string' ? styleId : null
  for (let hops = 0; id && hops < 32; hops++) {
    const info = storage.styles?.get(id)
    const fam = own(info?.display)
    if (fam) return fam
    id = info?.basedOn ?? null
  }
  for (const info of storage.styles?.values() ?? []) {
    if (info.isDefault && info.type === 'paragraph')
      return own(info.display) ?? storage.docDefaults?.asciiFont ?? null
  }
  return storage.docDefaults?.asciiFont ?? null
}

function memoised(
  getStorage: () => ListNumberingStorage | undefined,
  resolve: (styleId: unknown, storage: ListNumberingStorage | undefined) => string | null,
): FaceOf {
  const memo = new WeakMap<object, Map<string, string | null>>()
  return (styleId) => {
    const storage = getStorage()
    if (!storage?.styles) return resolve(styleId, storage)
    let m = memo.get(storage.styles)
    if (!m) memo.set(storage.styles, (m = new Map()))
    const k = typeof styleId === 'string' ? styleId : ''
    let fam = m.get(k)
    if (fam === undefined) m.set(k, (fam = resolve(styleId, storage)))
    return fam
  }
}

export function asciiFamilyResolver(getStorage: () => ListNumberingStorage | undefined): FaceOf {
  return memoised(getStorage, inheritedAsciiFamily)
}

export function eaFamilyResolver(getStorage: () => ListNumberingStorage | undefined): FaceOf {
  return memoised(getStorage, inheritedEaFamily)
}

export interface RunFaceAttrs {
  font?: string | null
  fontAscii?: string | null
  eastAsiaFont?: string | null
  eaSlotEmpty?: boolean | null
  rawRPr?: string | null
}

export function runFaceDecls(
  attrs: RunFaceAttrs,
  cs: string | null,
): { decls: string[]; family: string | null; cutAdjusted: boolean } {
  if (!attrs.font && !attrs.fontAscii && !cs) return { decls: [], family: null, cutAdjusted: false }
  const { ascii, eastAsia: ea, declaredEa } = runSlotFaces(attrs)
  const decls: string[] = []
  const explicitEa = declaredEa ? wordSlotFaces(null, declaredEa).eastAsia : null
  if (explicitEa && !attrs.eaSlotEmpty)
    decls.push(`--doc-east-asian-font:${cssFontFamily(explicitEa)}`)
  const family = cs
    ? cssCsFontFamily(cs, ascii ?? undefined, ea ?? undefined)
    : cssRunFontFamily(ascii, ea)
  decls.push(`font-family:${family}`, `--doc-run-ff:${family}`)
  const lh = Math.max(...[cs, ascii ?? ea].filter(Boolean).map((f) => lineHeightFactor(f!)))
  decls.push(`--doc-run-lh:${lh}`)
  return { decls, family, cutAdjusted: cutAdjustedAlias(family) }
}
