import { latexToOmml } from '@neuprose/docx-engine/math'
import {
  addElement,
  equationSourceComment,
  standaloneWordEquation,
  equationSourceFromRawXml,
  findGroupChild,
  patchGroupChildText,
  type Paragraph,
  type TextElement,
  type TextRun,
} from '@neuprose/pptx-engine'
import { ommlToText } from './omml-linear'
import {
  GuidedError,
  register,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

interface EquationStyle {
  fontSizePt?: number
  color?: string
}

function equationStyle(op: Op): EquationStyle {
  const style: EquationStyle = {}
  if (op.fontSizePt !== undefined) {
    if (
      typeof op.fontSizePt !== 'number' ||
      !Number.isFinite(op.fontSizePt) ||
      op.fontSizePt <= 0 ||
      op.fontSizePt > 400
    )
      throw new GuidedError(`op "${op.op}": "fontSizePt" must be greater than 0 and at most 400.`)
    style.fontSizePt = op.fontSizePt
  }
  if (op.color !== undefined) {
    if (typeof op.color !== 'string' || !/^#?[0-9a-f]{6}$/i.test(op.color))
      throw new GuidedError(`op "${op.op}": "color" must be a six-digit RGB color.`)
    style.color = `#${op.color.replace(/^#/, '').toUpperCase()}`
  }
  return style
}

function escapeText(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

export function equationRun(latex: string, style: EquationStyle = {}): TextRun {
  const valid = equationStyle({ op: 'insertEquation', ...style })
  const fontSize = valid.fontSizePt ?? 24,
    color = valid.color ?? '#000000'
  const wordStyle = `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="${Math.round(fontSize * 2)}"/><w:color w:val="${color.slice(1)}"/></w:rPr>`

  const inner = latexToOmml(latex).replace(
    /<m:r>(<m:rPr>[\s\S]*?<\/m:rPr>)?/g,
    (_match, mathStyle: string | undefined) => `<m:r>${mathStyle ?? ''}${wordStyle}`,
  )
  const oMath = `<m:oMath xmlns:m="${M_NS}" xmlns:w="${W_NS}">${inner}</m:oMath>`
  return nativeMathRun(oMath, fontSize, color, latex)
}

export function originalWordEquationRun(omml: string, style: EquationStyle = {}): TextRun {
  const valid = equationStyle({ op: 'insertEquation', ...style })
  return nativeMathRun(standaloneWordEquation(omml), valid.fontSizePt ?? 24, valid.color ?? '#000000')
}

function nativeMathRun(oMath: string, fontSize: number, color: string, latex?: string): TextRun {
  const text = ommlToText(oMath) || latex?.trim() || '∎'
  const rawXml =
    `<mc:AlternateContent xmlns:mc="${MC_NS}"><mc:Choice xmlns:a14="${A14_NS}" Requires="a14">` +
    `<a14:m><m:oMathPara xmlns:m="${M_NS}"><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>${oMath}</m:oMathPara></a14:m>` +
    (latex ? equationSourceComment(latex, oMath) : '') +
    `</mc:Choice><mc:Fallback><a:r><a:rPr lang="en-US" dirty="0" sz="${Math.round(fontSize * 100)}"><a:solidFill><a:srgbClr val="${color.slice(1)}"/></a:solidFill><a:latin typeface="Cambria Math"/></a:rPr><a:t>${escapeText(text)}</a:t></a:r></mc:Fallback></mc:AlternateContent>`
  return {
    text,
    rawXml,
    fontSize,
    color,
    fontFamily: 'Cambria Math',
    equation: latex ? { omml: oMath, latex, source: 'stored-latex' } : { omml: oMath, source: 'omml' },
  }
}

function requireLatex(op: Op): string {
  if (typeof op.latex !== 'string' || !op.latex.trim()) {
    throw new GuidedError(
      `op "${op.op}" needs "latex": the formula, e.g. "E = mc^2" or "\\\\frac{a}{b}".`,
    )
  }
  try {
    latexToOmml(op.latex)
  } catch (e) {
    throw new GuidedError(
      `op "${op.op}": "latex" uses syntax the converter does not cover (${(e as Error).message}). Supported: \\\\frac, \\\\sqrt, ^, _, \\\\sum/\\\\int with limits, \\\\left( \\\\right), matrices, Greek letters, \\\\text{}.`,
    )
  }
  return op.latex
}

function requirePosition(op: Op): 'start' | 'end' {
  if (op.position === undefined || op.position === 'end') return 'end'
  if (op.position === 'start') return 'start'
  throw new GuidedError(`op "${op.op}": "position" must be "start" or "end" (default end).`)
}

function optionalBox(op: Op): { x: number; y: number; cx: number; cy: number } | undefined {
  if (op.box === undefined) return undefined
  const b = op.box as Record<string, unknown> | null
  const n = (k: string) =>
    typeof b?.[k] === 'number' && Number.isFinite(b[k]) ? (b[k] as number) : null
  const x = n('x')
  const y = n('y')
  const cx = n('cx') ?? n('w')
  const cy = n('cy') ?? n('h')
  if (x == null || y == null || cx == null || cy == null || cx <= 0 || cy <= 0) {
    throw new GuidedError(
      `op "${op.op}": "box" must be an EMU rect {x, y, cx, cy} for the new text box.`,
    )
  }
  return { x, y, cx, cy }
}

register({
  name: 'insertEquation',
  validate(op, ctx) {
    requireLatex(op)
    equationStyle(op)
    requirePosition(op)
    const box = optionalBox(op)
    if (box) {
      resolveSlide(ctx, op)
      if (op.target?.el !== undefined) {
        throw new GuidedError(
          `op "${op.op}": give either target.el (existing text) or "box" (new text box), not both.`,
        )
      }
      return
    }
    if (op.target?.el === undefined) {
      throw new GuidedError(
        `op "${op.op}" needs target.el (a text or shape element) or "box": {x, y, cx, cy} to create a text box for the formula.`,
      )
    }
    resolveElement(ctx, op, { types: ['text', 'shape'] })
  },
  apply(op, ctx): OpRecord {
    const run = equationRun(requireLatex(op), equationStyle(op))
    const position = requirePosition(op)
    const box = optionalBox(op)
    const paragraph: Paragraph = { runs: [run], align: 'center' }
    if (box) {
      const { slide } = resolveSlide(ctx, op)
      const el = addElement(slide, { kind: 'textbox', offset: box, paragraphs: [paragraph] })
      return { op, created: [el.id], after: { text: run.text } }
    }
    const { el } = resolveElement(ctx, op, { types: ['text', 'shape'] })
    const te = el as TextElement
    if (!te.text) te.text = { paragraphs: [] }
    const paragraphs = te.text.paragraphs
    const onlyMark =
      paragraphs.length === 1 && paragraphs[0]!.runs.every((r) => !r.text && !r.field && !r.rawXml)
    if (onlyMark) paragraphs.splice(0, 1, paragraph)
    else if (position === 'start') paragraphs.unshift(paragraph)
    else paragraphs.push(paragraph)
    te.dirty = true
    return { op, after: { text: run.text, paragraphs: paragraphs.length } }
  },
})

function equationTarget(op: Op, ctx: OpContext): { te: TextElement; commit: () => void } {
  if (op.group !== undefined) {
    const { slide, index } = resolveSlide(ctx, op)
    const groupId = resolveGroup(op, index, slide.elements)
    const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
    const child = findGroupChild(slide, groupId, id)?.child
    if (!child || (child.type !== 'text' && child.type !== 'shape'))
      throw new GuidedError(`op "${op.op}": no text child "${id}" in group "${groupId}".`)
    const te = child as TextElement
    return {
      te,
      commit: () => {
        te.dirty = true
        if (!patchGroupChildText(slide, groupId, te))
          throw new GuidedError(
            `op "${op.op}": the formula child could not be written in group "${groupId}".`,
          )
      },
    }
  }
  const te = resolveElement(ctx, op, { types: ['text', 'shape'] }).el as TextElement
  return {
    te,
    commit: () => {
      te.dirty = true
    },
  }
}

function equationAt(op: Op, te: TextElement): TextRun {
  const index = op.equationIndex ?? 0
  if (typeof index !== 'number' || !Number.isSafeInteger(index) || index < 0)
    throw new GuidedError(`op "${op.op}": "equationIndex" must be a nonnegative integer.`)
  const runs =
    te.text?.paragraphs
      .flatMap((p) => p.runs)
      .filter((run) => run.rawXml && equationSourceFromRawXml(run.rawXml)) ?? []
  if (!runs[index])
    throw new GuidedError(
      `op "${op.op}": equation index ${index} is out of range; this element has ${runs.length} equation(s).`,
    )
  return runs[index]!
}

register({
  name: 'setEquation',
  validate(op, ctx) {
    requireLatex(op)
    equationStyle(op)
    equationAt(op, equationTarget(op, ctx).te)
  },
  apply(op, ctx): OpRecord {
    const { te, commit } = equationTarget(op, ctx)
    const run = equationAt(op, te),
      before = equationSourceFromRawXml(run.rawXml!)
    const requested = equationStyle(op)
    const paragraph = te.text?.paragraphs.find((p) => p.runs.includes(run))
    const replacement = equationRun(requireLatex(op), {
      fontSizePt: requested.fontSizePt ?? run.fontSize ?? paragraph?.defRPr?.fontSize ?? 18,
      color: requested.color ?? run.color ?? paragraph?.defRPr?.color ?? '#000000',
    })
    Object.assign(run, replacement)
    commit()
    return {
      op,
      before,
      after: { equationIndex: op.equationIndex ?? 0, equation: replacement.equation },
    }
  },
})
