import type { Editor } from '@tiptap/core'
import { diagramLanguage, renderDiagram, type DiagramLanguage } from '../editor/diagrams'
import { parseDocText } from './docText'
import type { MarkedToken } from './markdownStyle'
import { lexMarkdownSource } from './sourceSplice'

type Status = 'missing' | 'unchecked' | 'missingAnchor' | 'diagramError'
export interface ResourceIssue { status: Status; target: string; from: number; to: number }
export interface ResourceReport { checked: number; issues: ResourceIssue[]; partial: boolean }

function headingText(token: MarkedToken): string {
  if (token.tokens?.length) return token.tokens.map(headingText).join('')
  return token.type === 'html' ? '' : token.text ?? ''
}

export async function checkMarkdownResources(editor: Editor, source: string,
  checkPaths: (paths: string[]) => Promise<('present' | 'missing' | 'unchecked')[]>): Promise<ResourceReport> {
  const report: ResourceReport = { checked: 0, issues: [], partial: false }
  if (source.length > 2_000_000) return { ...report, partial: true }
  const normalized = source.replace(/\r\n?/g, '\n'), { body } = parseDocText(normalized)
  const tokens = lexMarkdownSource(editor, body)
  if (!tokens) return { ...report, partial: true }
  const refs: { target: string; from: number; to: number; diagram?: DiagramLanguage; code?: string }[] = []
  const anchors = new Set<string>(), headingIds = new Set<string>(), base = normalized.length - body.length
  function descend(token: MarkedToken, start: number, end: number): number {
    const found = normalized.indexOf(token.raw, start)
    const exact = found >= start && found + token.raw.length <= end
    const from = exact ? found : start
    const to = exact ? found + token.raw.length : end
    if (token.type === 'heading' && token.text) {
      const slug = headingText(token).trim().toLowerCase().replace(/[^\p{L}\p{N}\p{M}\s_-]/gu, '').replace(/\s+/g, '-')
      let id = slug
      for (let suffix = 1; headingIds.has(id); suffix++) id = slug + '-' + suffix
      headingIds.add(id)
      anchors.add(id)
    } else if (token.type === 'html' && /\b(?:id|name)\s*=/i.test(token.raw)) {
      // Template contents are inert, so parsing an anchor cannot load its enclosing media.
      const template = document.createElement('template')
      template.innerHTML = token.raw
      for (const node of template.content.querySelectorAll('[id],a[name]')) {
        if (node.id) anchors.add(node.id)
        const name = node.tagName === 'A' && node.getAttribute('name')
        if (name) anchors.add(name)
      }
    }
    const diagram = token.type === 'code' ? diagramLanguage(token.lang) : null
    if ((token.type === 'link' || token.type === 'image') && token.href || diagram) {
      if (refs.length >= 500 || !exact) report.partial = true
      else refs.push({ target: diagram ?? token.href!, from, to, ...(diagram ? { diagram, code: token.text ?? '' } : {}) })
    }
    const children = token.items ?? token.tokens ?? token.nestedTokens ??
      [...(token.header ?? []), ...(token.rows ?? []).flat()].flatMap(cell => cell.tokens ?? [])
    let cursor = from
    for (const child of children) cursor = descend(child, cursor, to)
    return exact ? to : cursor
  }
  let cursor = base
  for (const token of tokens) cursor = descend(token, cursor, normalized.length)
  const paths = [...new Set(refs.filter(item => !item.diagram).map(item => item.target.split(/[?#]/, 1)[0]!).filter(path =>
    path.length > 0 && path.length <= 4096 && !/^([/\\]|[a-z][a-z\d+.-]*:)/i.test(path)))]
  const statuses = new Map<string, 'present' | 'missing' | 'unchecked'>()
  for (let i = 0; i < paths.length; i += 128) {
    const group = paths.slice(i, i + 128), result = await checkPaths(group)
    group.forEach((path, index) => statuses.set(path, result[index] ?? 'unchecked'))
  }
  for (const ref of refs) {
    let status: Status | undefined, target = ref.target
    if (ref.diagram) {
      const result = await renderDiagram(ref.diagram, ref.code ?? '')
      if (!result.ok) { status = 'diagramError'; target = result.error }
    } else if (target.startsWith('#')) {
      try { if (target !== '#' && !anchors.has(decodeURIComponent(target.slice(1)))) status = 'missingAnchor' }
      catch { status = 'unchecked' }
    } else {
      const path = target.split(/[?#]/, 1)[0]!
      const file = statuses.get(path)
      if (file === 'missing') status = 'missing'
      else if (file !== 'present' || target.includes('#')) status = 'unchecked'
    }
    if (status) report.issues.push({ status, target, from: ref.from, to: ref.to })
    if (status !== 'unchecked') report.checked++
  }
  return report
}
