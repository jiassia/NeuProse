import { resolveLatexDependency, type LatexLocation, type LatexProjectIndex } from './project-index'

export type DependencyIssueKind = 'duplicateLabel' | 'unknownLabel' | 'unknownCitation' |
  'unusedCitation' | 'missingDependency' | 'manualDependency' | 'duplicateCitation'

export interface DependencyIssue extends LatexLocation {
  kind: DependencyIssueKind
  name: string
}

/** Inspect only the selected root's reachable documents and bibliography databases. */
export function auditLatexDependencies(index: LatexProjectIndex, rootId: string,
  files: readonly { id: string; relativePath: string }[], partial: boolean, directoryInventory = true) {
  const sources = new Set([rootId]), databases = new Set<string>()
  const paths = new Map<string, string[]>(), names = new Map<string, string>()
  for (const file of files) {
    names.set(file.id, file.relativePath)
    paths.set(file.relativePath, [...paths.get(file.relativePath) ?? [], file.id])
  }
  const issues: DependencyIssue[] = []
  const add = (location: LatexLocation, kind: DependencyIssueKind, name: string) =>
    issues.push({ fileId: location.fileId, revision: location.revision, from: location.from, to: location.to, kind, name })

  // Binary graphics are in the directory inventory but never enter the text index.
  const edgesBySource = new Map<string, typeof index.edges>()
  for (const edge of index.edges) {
    const group = edgesBySource.get(edge.fileId)
    if (group) group.push(edge)
    else edgesBySource.set(edge.fileId, [edge])
  }
  let externalSources = false
  for (const id of sources) {
    for (const edge of edgesBySource.get(id) ?? []) {
      const resolved = resolveLatexDependency(names.get(id) ?? '', edge.target, edge.kind, paths)
      if (!resolved.fileId) {
        if (edge.kind !== 'graphic' && !directoryInventory) externalSources = true
        add(edge, directoryInventory && !partial && resolved.status === 'not-indexed' ? 'missingDependency' : 'manualDependency', edge.target)
      } else if (edge.kind === 'source') sources.add(resolved.fileId)
      else if (edge.kind === 'bibliography') databases.add(resolved.fileId)
    }
  }
  // Indexing marks dynamic commands separately from literal dependency edges.
  for (const item of index.unresolved) if (sources.has(item.fileId) &&
      (item.reason === 'dynamic' || item.reason === 'incomplete' || item.reason === 'cycle')) {
    add(item, 'manualDependency', item.value || item.command)
  }
  const labels = new Set<string>(), cited = new Set<string>(), keys = new Set<string>()
  for (const group of [
    { entries: index.labels.filter(item => sources.has(item.fileId)).map(item => ({ location: item, name: item.name })), names: labels, duplicate: 'duplicateLabel' as const },
    { entries: index.bibliography.filter(item => databases.has(item.fileId)).map(item => ({ location: item, name: item.key })), names: keys, duplicate: 'duplicateCitation' as const },
  ]) {
    const duplicates = new Set<string>()
    for (const entry of group.entries) {
      if (group.names.has(entry.name)) duplicates.add(entry.name)
      group.names.add(entry.name)
    }
    for (const entry of group.entries) if (duplicates.has(entry.name)) add(entry.location, group.duplicate, entry.name)
  }
  const complete = index.complete && !partial && !externalSources
  let citeAll = false
  for (const item of index.references) {
    if (!sources.has(item.fileId)) continue
    if (item.kind === 'citation') {
      if (item.command === 'nocite' && item.name === '*') { citeAll = true; continue }
      cited.add(item.name)
      if (!keys.has(item.name) && complete) add(item, 'unknownCitation', item.name)
    } else if (!labels.has(item.name) && complete) add(item, 'unknownLabel', item.name)
  }
  if (complete && !citeAll)
    for (const entry of index.bibliography) if (databases.has(entry.fileId) && !cited.has(entry.key))
      add(entry, 'unusedCitation', entry.key)
  return issues
}
