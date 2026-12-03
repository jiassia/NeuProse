import { renderMermaid } from './markdown-mermaid'
import { renderWavedrom } from './markdown-wavedrom'

export type DiagramResult = { ok: true; svg: string } | { ok: false; error: string }

export async function renderDiagram(language: string, source: string): Promise<{ svg?: string; error?: string }> {
  const result = language === 'wavedrom' ? await renderWavedrom(source) : await renderMermaid(source)
  return result.ok ? { svg: result.svg } : { error: result.error }
}
