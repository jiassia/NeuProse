import type { RenderNode } from '@neuprose/pptx-render'

export type ContextElementType =
  'table' | 'chart' | 'picture' | 'model3d' | 'shape' | 'textShape' | 'mixed' | null
export type ContextTab =
  'tableDesign' | 'chartDesign' | 'pictureFormat' | 'model3dFormat' | 'shapeFormat'

export interface ContextTabRequest {
  tab: ContextTab
  seq: number
}

function nodeHasVisibleText(node: RenderNode): boolean {
  if (node.type === 'text' || node.type === 'shape') {
    return (node.text?.lines ?? []).some((line) =>
      line.runs.some((run) => run.text.trim().length > 0),
    )
  }
  return node.type === 'group' && node.children.some(nodeHasVisibleText)
}

export function contextElementTypeForNode(node: RenderNode): ContextElementType {
  if (node.type === 'picture' && node.model3d) return 'model3d'
  if (node.type === 'picture' && node.ole) return 'shape'
  if (node.type === 'table' || node.type === 'chart' || node.type === 'picture') return node.type
  if (node.type === 'shape') return nodeHasVisibleText(node) ? 'textShape' : 'shape'
  if (node.type === 'group') return nodeHasVisibleText(node) ? 'textShape' : 'shape'
  return null
}

export function contextTabForElement(type: ContextElementType): ContextTab | null {
  if (type === 'table') return 'tableDesign'
  if (type === 'chart') return 'chartDesign'
  if (type === 'model3d') return 'model3dFormat'

  if (type === 'picture' || type === 'mixed') return 'pictureFormat'
  if (type === 'shape' || type === 'textShape') return 'shapeFormat'
  return null
}

export function autoContextTabForElement(type: ContextElementType): ContextTab | null {
  const tab = contextTabForElement(type)
  return tab === 'shapeFormat' ? null : tab
}

export function contextualTabFor(node: RenderNode): ContextTab | null {
  return contextTabForElement(contextElementTypeForNode(node))
}
