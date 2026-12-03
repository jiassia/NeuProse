import type { MindMapTreeNode } from '@neuprose/agent-core'

export function parseTextMindMap(source: string): MindMapTreeNode | null {
  const lines = source.replace(/\r\n?/g, '\n').trim().split('\n')
  if (lines.length < 3 || lines.length > 121 || !lines[0]!.trim()) return null
  const root: MindMapTreeNode = { label: lines[0]!.trim(), children: [] }
  const stack: { indent: number; node: MindMapTreeNode }[] = [{ indent: -1, node: root }]
  for (const line of lines.slice(1)) {
    const match = /^([ │\t]*)(?:├|└)[─-]+\s*(\S.*)$/.exec(line)
    if (!match) return null
    const indent = match[1]!.replace(/\t/g, '    ').length
    while (stack.length > 1 && stack[stack.length - 1]!.indent >= indent) stack.pop()
    if (stack.length > 8 || (stack.length === 1 && indent !== 0)) return null
    const node: MindMapTreeNode = { label: match[2]!.trim() }
    const parent = stack[stack.length - 1]!.node
    if (!parent.children) parent.children = []
    parent.children.push(node)
    stack.push({ indent, node })
  }
  return root
}

export function textMindMapToMermaid(root: MindMapTreeNode): string | null {
  const lines = ['mindmap']
  let count = 0
  const visit = (node: MindMapTreeNode, depth: number): boolean => {
    if (/["\r\n]|#\w+;/.test(node.label)) return false
    lines.push(`${'  '.repeat(depth + 1)}n${count++}["${node.label}"]`)
    return (node.children ?? []).every((child) => visit(child, depth + 1))
  }
  return visit(root, 0) ? lines.join('\n') : null
}
