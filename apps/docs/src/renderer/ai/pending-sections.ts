import type { Editor } from '@tiptap/core'
import type { Node as PmDocNode } from '@tiptap/pm/model'
import type { SectionInfo } from '@neuprose/docx-engine'
import { markDocSeen } from './tools'

export function sectionIndexAtBlock(
  pmDoc: PmDocNode,
  sections: SectionInfo[],
  topIndex: number,
): number {
  if (sections.length === 0) return 0
  let docxIndex: number | null = null
  for (let i = Math.min(topIndex, pmDoc.childCount - 1); i >= 0; i--) {
    const node = pmDoc.child(i)
    const di = node.attrs?.docxIndex as number | null | undefined
    if (di !== null && di !== undefined) {
      docxIndex = di
      break
    }
    const genXml = node.attrs?.genXml
    if (i < topIndex && typeof genXml === 'string' && genXml.includes('<w:sectPr')) {
      const pending = sectionIndexAtBlock(pmDoc, sections, i)
      if (sections[pending]?.pendingBreak && genXml.includes(sections[pending]!.sectPrXml)) {
        return Math.min(pending + 1, sections.length - 1)
      }
    }
  }
  const s = docxIndex === null ? 0 : sections.findIndex((sec) => docxIndex! <= sec.lastBlockIndex)
  return s >= 0 ? s : sections.length - 1
}

// 查找待保存分节符节点位置与内容，供预校验与提交共用
function findPendingSectBreak(
  editor: Editor,
  sections: SectionInfo[],
  index: number,
): { pos: number; node: PmDocNode; genXml: string } | null {
  const sec = sections[index]
  if (!sec?.pendingBreak) return null
  const pmDoc = editor.state.doc
  let pos = 0
  for (let i = 0; i < pmDoc.childCount; i++) {
    const node = pmDoc.child(i)
    const genXml = node.attrs.genXml
    if (
      node.type.name === 'docProtected' &&
      typeof genXml === 'string' &&
      genXml.includes(sec.sectPrXml) &&
      sectionIndexAtBlock(pmDoc, sections, i) === index
    ) {
      return { pos, node, genXml }
    }
    pos += node.nodeSize
  }
  return null
}

// 预检指定待保存分节符是否仍然完整存在于编辑器中
export function hasPendingSectBreak(
  editor: Editor,
  sections: SectionInfo[],
  index: number,
): boolean {
  return findPendingSectBreak(editor, sections, index) !== null
}

export function patchPendingSectPr(
  editor: Editor,
  sections: SectionInfo[],
  index: number,
  nextXml: string,
): boolean {
  const found = findPendingSectBreak(editor, sections, index)
  if (!found) return false
  editor.view.dispatch(
    editor.state.tr.setNodeMarkup(found.pos, undefined, {
      ...found.node.attrs,
      genXml: found.genXml.replace(sections[index]!.sectPrXml, nextXml),
    }),
  )
  markDocSeen(editor)
  return true
}
