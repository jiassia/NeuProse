import {
  encodeRunLink,
  type Paragraph,
  type ParagraphFormatPatch,
  type TextRun,
} from '@neuprose/pptx-engine'
import type { EditParagraph } from './types'

function hex6(c?: string): string | undefined {
  return c?.replace(/^#/, '').slice(0, 6).toUpperCase()
}

const FONT_ALIAS: Record<string, string> = {
  微软雅黑: 'microsoft yahei',
  苹方: 'pingfang sc',
  宋体: 'simsun',
  黑体: 'simhei',
  楷体: 'kaiti',
  仿宋: 'fangsong',
  等线: 'dengxian',
}
function fontKey(name?: string): string | undefined {
  if (!name) return undefined
  return FONT_ALIAS[name] ?? name.toLowerCase()
}

function templateParagraph(
  oldParas: Paragraph[],
  p: EditParagraph,
  pi: number,
): Paragraph | undefined {
  if (p.srcPara != null) return oldParas[p.srcPara]
  return oldParas[pi] ?? oldParas[oldParas.length - 1]
}

function dominantRun(runs: TextRun[]): TextRun | undefined {
  let best: TextRun | undefined
  for (const run of runs) {
    if (run.field || run.hyperlink || run.hyperlinkRId || run.hyperlinkAction) continue
    if (!best || run.text.length > best.text.length) best = run
  }
  return best
}

export function applyEditParagraphs(oldParas: Paragraph[], edited: EditParagraph[]): Paragraph[] {
  return edited.map((p, pi) => {
    const oldPara = templateParagraph(oldParas, p, pi)

    const collapsed =
      p.runs.length === 1 && p.runs[0]!.srcRun == null && (oldPara?.runs.length ?? 0) > 1
        ? dominantRun(oldPara!.runs)
        : undefined
    return {
      ...oldPara,
      runs: p.runs.map((r, ri) => {
        const oldRun =
          r.srcRun != null
            ? oldPara?.runs[r.srcRun]
            : (collapsed ?? oldPara?.runs[ri] ?? oldPara?.runs[0])
        const merged = {
          ...oldRun,
          text: r.text,
          bold: r.bold ?? oldRun?.bold,
          italic: r.italic ?? oldRun?.italic,
          underline: r.underline ?? oldRun?.underline,
          strike: r.strike ?? oldRun?.strike,
          fontSize: r.fontSize ?? oldRun?.fontSize,
          fontFamily: r.fontFamily ?? oldRun?.fontFamily,
          color: r.color ?? oldRun?.color,

          redact: r.redact === undefined ? oldRun?.redact : r.redact || undefined,
        }

        if (r.baseline != null && Math.sign(r.baseline) !== Math.sign(oldRun?.baseline ?? 0)) {
          if (r.baseline === 0) delete merged.baseline
          else merged.baseline = r.baseline
        }
        if (merged.strike === false) delete merged.strikeStyle
        if (merged.rawXml && r.text !== oldRun?.text) delete merged.rawXml

        if (r.color != null && hex6(r.color) !== hex6(oldRun?.color)) {
          delete merged.colorFollowsTheme
          delete merged.colorInherited
          delete merged.colorNodeXml
        }

        if (r.fontFamily != null && fontKey(r.fontFamily) !== fontKey(oldRun?.fontFamily)) {
          delete merged.latinFont
          delete merged.eaFont
          delete merged.fontImplicit
        }

        if (merged.underline === false) delete merged.underlineStyle

        if (r.underline != null && r.underline !== oldRun?.underline) {
          delete merged.underlineImplicit
        }

        const keepsLink =
          r.link !== undefined
            ? !!r.link
            : oldRun?.hyperlink !== undefined || oldRun?.hyperlinkRId !== undefined
        if (
          r.underline != null &&
          (!oldRun?.underlineImplicit || keepsLink) &&
          r.underline !== (oldRun?.underline ?? false)
        ) {
          if (r.underline) delete merged.underlineExplicitNone
          else merged.underlineExplicitNone = true
        }
        if (r.strike != null && r.strike !== (oldRun?.strike ?? false)) {
          if (r.strike) delete merged.strikeExplicitNone
          else merged.strikeExplicitNone = true
        }

        const newLink = r.link ? encodeRunLink(r.link) : undefined
        if (
          r.link !== undefined &&
          newLink !== oldRun?.hyperlink &&
          (newLink || oldRun?.hyperlink)
        ) {
          if (newLink) {
            merged.hyperlink = newLink

            delete merged.hyperlinkRId
            delete merged.hyperlinkAction
            delete merged.hyperlinkTooltip
          } else {
            delete merged.hyperlink
            delete merged.hyperlinkRId
            delete merged.hyperlinkAction
            delete merged.hyperlinkTooltip

            if (merged.underlineImplicit) {
              merged.underline = false
              delete merged.underlineImplicit
              delete merged.underlineStyle
            }
          }
        }

        if (r.fontSize != null && r.fontSize !== oldRun?.fontSize) {
          delete merged.fontSizeImplicit
        }

        if (r.bold != null && r.bold !== (oldRun?.bold ?? false)) delete merged.boldImplicit
        if (r.italic != null && r.italic !== (oldRun?.italic ?? false)) delete merged.italicImplicit
        return merged
      }),
      align: p.align ?? oldPara?.align,

      ...(p.level != null && p.level !== (oldPara?.level ?? 0)
        ? {
            level: p.level || undefined,
            ...(oldPara?.pPrExplicit?.marL && oldPara.indent != null && oldPara.indent < 0
              ? { marL: -oldPara.indent * (p.level + 1) }
              : {}),
          }
        : {}),

      ...(p.align != null && oldPara && p.align !== oldPara.align
        ? { pPrExplicit: { ...oldPara.pPrExplicit, align: true } }
        : {}),
    }
  })
}

export type EditParagraphFormatPatch = ParagraphFormatPatch & {
  bulletImage?: { base64: string; ext: string }
}

export function collectParagraphFormatPatches(
  edited: EditParagraph[],
): Array<{ index: number; patch: EditParagraphFormatPatch }> {
  const out: Array<{ index: number; patch: EditParagraphFormatPatch }> = []
  edited.forEach((p, i) => {
    const patch: EditParagraphFormatPatch = {
      ...(p.bullet
        ? {
            bullet: p.bullet,
            ...(p.bullet === 'char' && p.bulletChar ? { bulletChar: p.bulletChar } : {}),
            ...(p.bullet === 'char' && p.bulletChar && p.bulletFont
              ? { bulletFont: p.bulletFont }
              : {}),
            ...(p.bullet === 'blip' && p.bulletImage ? { bulletImage: p.bulletImage } : {}),
          }
        : {}),
      ...(p.numType != null && p.bullet !== 'char' && p.bullet !== 'blip'
        ? { numType: p.numType }
        : {}),
      ...(p.startAt != null && p.bullet !== 'char' && p.bullet !== 'blip'
        ? { startAt: p.startAt }
        : {}),
      ...(p.lineSpacingPct != null ? { lineSpacingPct: p.lineSpacingPct } : {}),
      ...(p.spaceBeforePt != null ? { spaceBeforePt: p.spaceBeforePt } : {}),
      ...(p.spaceAfterPt != null ? { spaceAfterPt: p.spaceAfterPt } : {}),
      ...(p.rtl != null ? { rtl: p.rtl } : {}),
    }
    if (Object.keys(patch).length) out.push({ index: i, patch })
  })
  return out
}

export function levelsChanged(oldParas: Paragraph[], edited: EditParagraph[]): boolean {
  return edited.some((p, pi) => {
    if (p.level == null) return false
    const oldPara = templateParagraph(oldParas, p, pi)
    return p.level !== (oldPara?.level ?? 0)
  })
}

export function fontSizeDriftNote(
  oldParas: Paragraph[],
  edited: EditParagraph[],
  newParas: Paragraph[],
): string | undefined {
  if (!edited.some((p) => p.runs.some((r) => r.fontSize != null))) return undefined
  const sizes = (paras: Paragraph[]) =>
    [...new Set(paras.flatMap((p) => p.runs.filter((r) => r.text).map((r) => r.fontSize)))]
      .filter((v): v is number => typeof v === 'number')
      .sort((a, b) => a - b)
  const before = sizes(oldParas)
  const after = sizes(newParas)
  if (before.length === 0 || before.join() === after.join()) return undefined
  const fmt = (v: number[]) => v.map((n) => `${n}pt`).join('/')
  return `font size changed ${fmt(before)} → ${fmt(after)}; if the user did not ask to resize the text, resend setText with runs that carry only "text" so the original size is kept`
}
