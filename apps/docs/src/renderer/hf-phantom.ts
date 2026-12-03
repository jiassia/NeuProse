import {
  mergeStyleBorders,
  type DocDefaults,
  type HeaderFooter,
  type HfImage,
  type HfParagraph,
  type StyleDisplay,
  type StyleInfo,
} from '@neuprose/docx-engine'
import { hfParasOf } from './editor/hf-text'
import type { HfKind, HfResolved } from './hf-sections'

export interface HfPhantomSpec {
  normal: HfParagraph
  headerLine: HfParagraph
  footerLine: HfParagraph
}

interface StyleSource {
  styles: Map<string, StyleInfo>
  docDefaults?: DocDefaults
}

function blankPara(d: StyleDisplay | undefined, dd: DocDefaults | undefined): HfParagraph {
  const line = d?.lineRule || d?.lineSpacing || d?.lineRawTwips ? d : dd
  const borderSides = d?.borderSides ?? dd?.borderSides
  return {
    runs: [],
    ...(borderSides ? mergeStyleBorders(borderSides, undefined) : {}),
    align: 'left',

    emptyRunSizeHalfPoints: d?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20,
    ...((d?.fontAscii ?? dd?.asciiFont ?? d?.font)
      ? { emptyRunFontFamily: d?.fontAscii ?? dd?.asciiFont ?? d?.font }
      : {}),
    ...(line?.lineRule ? { lineRule: line.lineRule } : {}),
    ...(line?.lineRawTwips ? { lineRawTwips: line.lineRawTwips } : {}),
    ...(line?.lineSpacing ? { lineSpacing: line.lineSpacing } : {}),
    spaceBefore: d?.spaceBeforeTwips ?? dd?.spaceBeforeTwips ?? 0,
    spaceAfter: d?.spaceAfterTwips ?? dd?.spaceAfterTwips ?? 0,
  }
}

export function hfPhantomSpec(parsed: StyleSource): HfPhantomSpec {
  let normal: StyleInfo | undefined
  let header: StyleInfo | undefined
  let footer: StyleInfo | undefined
  for (const s of parsed.styles.values()) {
    if (s.type !== 'paragraph') continue
    if (s.isDefault) normal = s
    else if (s.styleId === 'Header' || /^header$/i.test(s.name)) header = s
    else if (s.styleId === 'Footer' || /^footer$/i.test(s.name)) footer = s
  }
  const dd = parsed.docDefaults
  return {
    normal: blankPara(normal?.display, dd),
    headerLine: blankPara(header?.display ?? normal?.display, dd),
    footerLine: blankPara(footer?.display ?? normal?.display, dd),
  }
}

export function hfFooterLine(value: HeaderFooter | null, spec: HfPhantomSpec): HeaderFooter {
  return value ?? { text: '', paras: [spec.footerLine] }
}

export function hfWithPhantom(
  value: HeaderFooter | null,
  spec: HfPhantomSpec,
  images?: HfImage[] | null,
): HeaderFooter {
  const paras = value ? hfParasOf(value, images) : [spec.headerLine]
  const flow = paras.filter((p) => !p.boxAnchored)
  const last = flow[flow.length - 1]
  const lastAfter = last && !last.cells ? (last.spaceAfter ?? 0) : 0

  const spaceBefore = Math.max(0, (spec.normal.spaceBefore ?? 0) - lastAfter)
  return { ...(value ?? { text: '' }), paras: [...paras, { ...spec.normal, spaceBefore }] }
}

export function hfLayoutResolved(
  kind: HfKind,
  resolved: HfResolved,
  spec: HfPhantomSpec | null,
): HfResolved {
  if (!spec) return resolved
  if (kind === 'footer') return { ...resolved, value: hfFooterLine(resolved.value, spec) }
  if (resolved.value && resolved.owner !== 0) return resolved
  return { ...resolved, value: hfWithPhantom(resolved.value, spec, resolved.images) }
}
