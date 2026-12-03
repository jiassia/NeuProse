import type { Mermaid } from 'mermaid'
import type { DiagramResult } from './markdown-diagrams'

export const MERMAID_LANGUAGE = 'mermaid'

export const MERMAID_TEMPLATE = [
  '```mermaid',
  'flowchart LR',
  '    A[Start] --> B{Decision}',
  '    B -->|Yes| C[Done]',
  '    B -->|No| A',
  '```',
].join('\n')

let loading: Promise<Mermaid> | null = null

export function loadMermaid(): Promise<Mermaid> {
  loading ??= import('mermaid').then(({ default: mermaid }) => {
    mermaid.initialize({
      startOnLoad: false,
      securityLevel: 'strict',

      theme: 'default',

      htmlLabels: false,
      flowchart: { htmlLabels: false },
      suppressErrorRendering: true,
    })
    return mermaid
  })
  return loading
}

let renderSeq = 0

export async function renderMermaid(source: string): Promise<DiagramResult> {
  const mermaid = await loadMermaid()
  try {
    const id = `md-mermaid-${++renderSeq}`
    const { svg } = await mermaid.render(id, source)
    let output = svg.replace('</style>', `#${id} .mindmap-node > .basic.label-container ~ .label text{text-anchor:middle}</style>`)
    const root = /<svg\b[^>]*>/.exec(output)?.[0]
    if (root && /\bclass="[^"]*\bmindmapDiagram\b/.test(root)) {
      const viewBox = /\bviewBox="([^"]+)"/.exec(root)?.[1]
      const width = Number(viewBox?.trim().split(/[\s,]+/)[2])
      if (Number.isFinite(width) && width > 0) {
        output = output.replace(root, root.replace(/\bwidth="[^"]*"/, `width="${width}"`))
      }
    }
    return { ok: true, svg: output }
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  }
}
