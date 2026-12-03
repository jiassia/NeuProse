import type { Node as PmNode } from '@tiptap/pm/model'
import type { StyleInfo } from '@neuprose/docx-engine'

export interface HeadingRef {
  text: string
  level: number

  pos: number
}

export type HeadingStyles = ReadonlyMap<
  string,
  Pick<StyleInfo, 'headingLevel' | 'headingOutlineOff'>
>

const HEADING_CAPABLE: Record<string, true> = { docParagraph: true, docListItem: true }

export function collectHeadings(
  doc: PmNode,
  styles?: HeadingStyles,

  includeEmpty = false,
): HeadingRef[] {
  const out: HeadingRef[] = []
  doc.forEach((node, offset) => {
    if (node.type.name === 'docHeading') {
      if (includeEmpty || node.textContent.trim())
        out.push({ text: node.textContent, level: Number(node.attrs.level) || 1, pos: offset })
      return
    }
    if (!styles || HEADING_CAPABLE[node.type.name] !== true) return
    const styleId = typeof node.attrs?.styleId === 'string' ? node.attrs.styleId : ''
    const style = styleId ? styles.get(styleId) : undefined

    if (!style?.headingLevel || style.headingOutlineOff) return
    if (!includeEmpty && !node.textContent.trim()) return
    out.push({ text: node.textContent, level: style.headingLevel, pos: offset })
  })
  return out
}
