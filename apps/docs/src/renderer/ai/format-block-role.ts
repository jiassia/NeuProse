import type { Node } from '@tiptap/pm/model'
import type { ResolveCtx } from '@neuprose/docx-engine'

const label = /^(?:(figure|fig\.|图)|(续表|table|表))\s*[0-9]+(?:[.\-–][0-9]+)*(?:[a-z](?![a-z])|\([a-z]\))?(?![0-9])/iu
const sequence = /^\s*SEQ\s+"?(figure|fig\.?|table|图|表)"?(?=\s|$)/iu
const separator = /^(?:\s*[:：.．、]|\s*[–—]\s+|\s*\((?:continued|续)\)\s*[:：.．]?)/iu
const proseAfterNumber = /^\s*(?:shows?|presents?|reports?|summari[sz]es?|lists?|illustrates?|compares?|provides?|gives?|indicates?|contains?|demonstrates?|describes?|is|was|has|can|and|or)\b|^\s*(?:所示|显示|展示|给出|列出|呈现|汇总|比较|中的|说明|表明|包含|反映|描述|证实|记录了|可见|和|与|为)/iu
const subfigure = /^\([a-z]\)\s*\S/iu

type Role = 'heading' | 'body' | 'figureCaption' | 'tableCaption' | 'caption' | 'uncertain' | 'other'

/** Unstyled manuscript section labels retain their template body spacing. */
export function paginationHeading(role: Role, text: string): boolean {
  return role === 'heading' || (role === 'body' &&
    /^\d{1,2}\.?\s+(?:introductions?|background|materials and methods|methods?|results?(?: and discussion)?|discussion|conclusions?|reproducibility|references|acknowledg[e]?ments?|引言|绪论|方法|结果(?:与讨论)?|讨论|结论|参考文献|致谢)$/iu.test(text.normalize('NFKC').trim()))
}

export function inlineFigureParagraph(node: Node | null) {
  if (!node) return false
  return node.type.name === 'docParagraph' && node.childCount === 1 &&
    node.firstChild?.type.name === 'docInlineImage'
}

function figure(node: Node | null) {
  if (node?.type.name === 'docProtected')
    return ['image', 'drawing', 'chart', 'diagram'].includes(node.attrs.blockType)
  if (node?.type.name !== 'docParagraph' || node.textContent.trim()) return false
  let image = false
  node.forEach((child) => {
    if (child.type.name === 'docInlineImage') image = true
  })
  return image
}

/** An ambiguous label can be confirmed from the page only beside the matching object. */
export function adjacentCaptionCandidate(doc: Node, index: number) {
  const match = label.exec(doc.child(index).textContent.normalize('NFKC').trim())
  if (match?.[1] && figure(doc.maybeChild(index - 1))) return 'figureCaption'
  if (match?.[2] && doc.maybeChild(index + 1)?.type.name === 'docTable') return 'tableCaption'
  return undefined
}

export function formatBlockRole(doc: Node, index: number, ctx: ResolveCtx): Role {
  const node = doc.child(index)
  if (node.type.name === 'docHeading') return 'heading'
  if (node.type.name !== 'docParagraph' || !node.textContent.trim()) return 'other'
  const text = node.textContent.normalize('NFKC').trim()
  const match = label.exec(text)
  const captionRole = match?.[1] ? 'figureCaption' : match?.[2] ? 'tableCaption' : undefined
  const styleId = node.attrs.styleId as string | null
  const style = styleId ? ctx.styles.get(styleId) : ctx.defaultParaStyle
  if (style?.headingLevel && !style.headingOutlineOff) return 'heading'

  const afterFigure = figure(doc.maybeChild(index - 1))
  const beforeTable = doc.maybeChild(index + 1)?.type.name === 'docTable'
  let fieldRole: Role | undefined
  let inlineMath = false
  node.forEach((child) => {
    if (child.type.name === 'docInlineMath') inlineMath = true
    for (const mark of child.marks) {
      if (mark.type.name !== 'instrField') continue
      const field = sequence.exec(mark.attrs.instr ?? '')?.[1]?.toLowerCase()
      if (field && !fieldRole)
        fieldRole = field === 'table' || field === '表' ? 'tableCaption' : 'figureCaption'
    }
  })
  const captionStyle = /^(?:caption|题注)$/iu.test(styleId ?? '') ||
    /^(?:caption|题注)$/iu.test(style?.name ?? '')
  if (captionStyle) {
    return fieldRole ?? captionRole ??
      (beforeTable && !afterFigure ? 'tableCaption' : afterFigure && !beforeTable ? 'figureCaption' : 'caption')
  }
  if (inlineMath && !node.textContent.replace(/[\s()[\]（）、.\d]/gu, '')) return 'other'

  const suffix = match ? text.slice(match[0].length) : ''
  const adjacent = captionRole === 'tableCaption' ? beforeTable : afterFigure
  if (match && proseAfterNumber.test(suffix)) return 'body'
  if (fieldRole && (fieldRole === 'tableCaption' ? beforeTable : afterFigure)) return fieldRole
  if (captionRole && separator.test(suffix)) return adjacent ? captionRole : 'uncertain'
  if (beforeTable && match?.[2] === '续表') return 'tableCaption'
  if (fieldRole || (captionRole && adjacent) || match?.[2] === '续表') return 'uncertain'
  if (subfigure.test(text)) return afterFigure ? 'figureCaption' : 'uncertain'
  if (/^(?:title|subtitle|标题|副标题)$/iu.test(styleId ?? '') ||
      /^(?:title|subtitle|标题|副标题)$/iu.test(style?.name ?? '')) return 'other'
  if (text.length <= 70 && !/[。！？!?；;]|[.。]$/u.test(text) &&
      /^(?:[一二三四五六七八九十]+、|\([一二三四五六七八九十]+\)|\d+(?:\.\d+){1,5}\s+)\s*\S/u.test(text))
    return 'heading'
  return 'body'
}
