import { isFamilyInstalled } from '../../../font-metrics/src/index'
import type { FurnitureHf } from '../analyze/furniture'
import { stripTrailingStyleWords } from '../extract/fontname'
import type { IrPage, TextBlock } from '../ir'

const norm = (s: string): string =>
  s
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s\-_]/g, '')

const TIMES = [
  'Times New Roman',
  'Liberation Serif',
  'Tinos',
  'Nimbus Roman',
  'Nimbus Roman No9 L',
  'Times',
  'FreeSerif',
  'DejaVu Serif',
]
const HELVETICA = [
  'Helvetica',
  'Arial',
  'Liberation Sans',
  'Arimo',
  'Nimbus Sans',
  'Nimbus Sans L',
  'Helvetica Neue',
  'FreeSans',
  'DejaVu Sans',
]
const ARIAL = ['Arial', 'Liberation Sans', 'Arimo', 'Helvetica', 'Nimbus Sans', 'FreeSans']
const HELVETICA_NEUE = ['Helvetica Neue', 'Helvetica', 'Arial', 'Liberation Sans', 'Arimo']
const COURIER = [
  'Courier New',
  'Liberation Mono',
  'Cousine',
  'Nimbus Mono PS',
  'Nimbus Mono L',
  'Courier',
  'DejaVu Sans Mono',
]

const CLASSIC_MAP: Record<string, string[]> = {

  timesroman: TIMES,
  times: TIMES,
  timesnewroman: TIMES,
  timesnewromanps: TIMES,
  timesnewromanpsmt: TIMES,
  nimbusromno9l: TIMES,
  nimbusromanno9l: TIMES,
  nimbusroman: TIMES,
  liberationserif: TIMES,
  tinos: TIMES,
  thorndale: TIMES,
  cgtimes: TIMES,

  helvetica: HELVETICA,
  helveticaworld: HELVETICA,
  helveticalt: HELVETICA,
  helveticaltstd: HELVETICA,
  nimbussansl: HELVETICA,
  nimbussans: HELVETICA,

  arial: ARIAL,
  arialmt: ARIAL,
  liberationsans: ARIAL,
  arimo: ARIAL,
  albany: ARIAL,
  helveticaneue: HELVETICA_NEUE,
  helveticaneuelt: HELVETICA_NEUE,
  helveticaneueltstd: HELVETICA_NEUE,

  courier: COURIER,
  couriernew: COURIER,
  courierstd: COURIER,
  nimbusmonl: COURIER,
  nimbusmonol: COURIER,
  nimbusmono: COURIER,
  nimbusmonops: COURIER,
  liberationmono: COURIER,
  cousine: COURIER,
  cumberland: COURIER,
}

const classicFor = (key: string): string[] | undefined =>
  Object.hasOwn(CLASSIC_MAP, key) ? CLASSIC_MAP[key] : undefined

export type InstalledCheck = (family: string) => boolean

const TINY_TRACKING_EMS = 0.01

export function resolveOutputFamily(family: string, installed: InstalledCheck): string {
  if (!family || installed(family)) return family
  const stripped = stripTrailingStyleWords(family)
  if (stripped !== family && installed(stripped)) return stripped
  const candidates = classicFor(norm(family)) ?? classicFor(norm(stripped))
  if (candidates) {
    for (const cand of candidates) if (installed(cand)) return cand
  }
  return family
}

const textBlocksOf = (page: IrPage): TextBlock[] => [
  ...page.blocks.flatMap((b) => {
    if (b.kind === 'text') return [b]
    if (b.kind === 'table') return b.rows.flat().flatMap((cell) => cell.blocks)
    return []
  }),
  ...(page.footnotes ?? []).flatMap((f) => f.blocks),
]

export function applyOutputFontSubstitutions(
  pages: IrPage[],
  furnitureHf: readonly FurnitureHf[] = [],
  installed: InstalledCheck = isFamilyInstalled,
): void {
  const memo = new Map<string, string>()
  const resolve = (family: string): string => {
    let out = memo.get(family)
    if (out === undefined) {
      out = resolveOutputFamily(family, installed)
      memo.set(family, out)
    }
    return out
  }
  for (const page of pages) {
    for (const block of textBlocksOf(page)) {
      for (const line of block.lines) {
        for (const span of line.spans) {
          const out = resolve(span.fontFamily)
          if (out !== span.fontFamily) {
            span.fontFamily = out

            if (
              span.charSpacingPt !== undefined &&
              span.charSpacingPt > 0 &&
              span.charSpacingPt <= TINY_TRACKING_EMS * span.fontSize
            ) {
              delete span.charSpacingPt
            }
          }
        }
      }
    }
  }
  for (const hf of furnitureHf) hf.fontFamily = resolve(hf.fontFamily)
}
