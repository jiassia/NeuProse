import { useMemo, useState } from 'react'
import { PanelLeftClose } from 'lucide-react'
import { V2Icon } from '@neuprose/ui'
import type { LatexFileEntry, LatexWorkspace } from '../../shared/ipc'
import { auditLatexDependencies } from '../language/dependency-audit'
import type { LatexProjectIndex } from '../language'
import type { LxStrings } from '../workbench-strings'

export type SidebarPanel = 'files' | 'outline' | 'bib' | 'dependencies'
export type FileAction = 'create' | 'directory' | 'rename' | 'delete'
interface Node { name: string; path: string; directory: boolean; children: Map<string, Node>; file?: LatexFileEntry }

function makeTree(files: LatexFileEntry[], directories: string[]) {
  const root: Node = { name: '', path: '', directory: true, children: new Map() }
  const insert = (relativePath: string, file?: LatexFileEntry) => {
    const parts = relativePath.split('/').filter(Boolean)
    let parent = root
    for (const [i, name] of parts.entries()) {
      let node = parent.children.get(name)
      if (!node) {
        node = { name, path: parts.slice(0, i + 1).join('/'), directory: !file || i < parts.length - 1, children: new Map() }
        parent.children.set(name, node)
      }
      if (i === parts.length - 1 && file) node.file = file
      parent = node
    }
  }
  for (const directory of directories) insert(directory)
  for (const file of files) insert(file.relativePath.replace(/\\/g, '/'), file)
  return root
}

export function LeftSidebar({ s, panel, workspace, index, partial, activeId, rootId, canManage, canDelete, canCite,
  disabled, width, isDirty, pathOf, onPanel, onClose, onOpen, onRefresh, onRoot, onAction, onImport, onCite }: {
  s: LxStrings; panel: SidebarPanel; workspace: LatexWorkspace | null; index: LatexProjectIndex; partial: boolean
  activeId: string | null; rootId: string; canManage: boolean; canDelete: boolean; canCite: boolean; disabled: boolean
  width: number; isDirty: (id: string) => boolean; pathOf: (id: string) => string
  onPanel: (panel: SidebarPanel) => void; onClose: () => void; onOpen: (id: string, from?: number, revision?: string) => void
  onRefresh: () => void; onRoot: (id: string) => void; onAction: (action: FileAction, path?: string, fileId?: string) => void
  onImport: (path?: string) => void; onCite: (key: string) => void
}) {
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set())
  const [target, setTarget] = useState('')
  const [query, setQuery] = useState('')
  const tree = useMemo(() => makeTree(workspace?.files ?? [], workspace?.directories ?? []), [workspace])
  const active = workspace?.files.find((file) => file.id === activeId)
  const folder = (workspace?.directories ?? []).includes(target) ? target : ''
  const bib = index.bibliography.filter((entry) => entry.key.toLowerCase().includes(query.trim().toLowerCase()))
  const titles = { files: s.files, outline: s.outline, bib: s.bibliography, dependencies: s.dependencies }
  const label = titles[panel]
  const [shownIssues, setShownIssues] = useState(40)
  const issues = useMemo(() => panel === 'dependencies' && rootId
    ? auditLatexDependencies(index, rootId, workspace?.files ?? [], partial, workspace?.mode === 'directory') : [], [index, panel, partial, rootId, workspace])
  const iconButton = (name: string, icon: Parameters<typeof V2Icon>[0]['name'], action: () => void, unavailable?: boolean) => (
    <button type="button" className="icon-button" title={name} aria-label={name} disabled={unavailable} onClick={action}><V2Icon name={icon} size={15} /></button>
  )
  const rows = (parent: Node, depth = 0): React.ReactNode => [...parent.children.values()]
    .sort((a, b) => Number(b.directory) - Number(a.directory) || a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }))
    .map((node) => {
      if (node.directory) {
        const closed = collapsed.has(node.path)
        return <div key={node.path}>
          <button type="button" className={`tree-row folder-row${target === node.path ? ' selected' : ''}`} style={{ paddingInlineStart: 12 + depth * 13 }}
            aria-expanded={!closed} title={node.path} onClick={() => {
              setTarget(node.path)
              setCollapsed((previous) => { const next = new Set(previous); if (!next.delete(node.path)) next.add(node.path); return next })
            }}><V2Icon name={closed ? 'chevron-right' : 'chevron-down'} size={13} /><V2Icon name={closed ? 'folder' : 'folder-open'} size={15} /><span>{node.name}</span></button>
          {!closed && rows(node, depth + 1)}
        </div>
      }
      const file = node.file
      if (!file) return null
      return <button type="button" key={file.id} className={`tree-row file-row${activeId === file.id ? ' selected' : ''}`}
        style={{ paddingInlineStart: 26 + depth * 13 }} onClick={() => { setTarget(parent.path); onOpen(file.id) }} title={file.relativePath}
        aria-current={activeId === file.id ? 'true' : undefined}>
        <V2Icon name={file.kind === 'text' ? 'file-code' : 'file'} size={15} /><span>{file.name}</span>
        {file.id === rootId && <small className="latex-root-badge">{s.mainFile}</small>}
        {isDirty(file.id) && <i className="dirty-dot" aria-label={s.unsaved} />}
      </button>
    })
  return <aside id="latex-project-sidebar" className={`sidebar latex-project-sidebar${panel === 'outline' ? ' outline-pane' : ''}`} aria-label={label} style={{ width }}>
    <header className="sidebar-heading">
      <div><strong title={workspace?.name}>{workspace?.name || s.untitled}</strong>
        <small>{workspace?.mode === 'directory' ? s.directoryMode : workspace?.mode === 'file' ? s.fileMode : s.untitled}</small></div>
      {iconButton(s.refresh, 'refresh', onRefresh, disabled)}<button type="button" className="icon-button" data-testid="latex-sidebar-collapse" aria-expanded="true" aria-controls="latex-project-sidebar" title={s.collapseSidebar} aria-label={s.collapseSidebar} onClick={onClose}><PanelLeftClose size={16} aria-hidden="true" /></button>
    </header>
    <nav className="latex-sidebar-tabs" aria-label={s.project}>
      {(['files', 'outline', 'bib', 'dependencies'] as const).map((id) => <button key={id} type="button" aria-pressed={panel === id} onClick={() => onPanel(id)}>
        {titles[id]}</button>)}
    </nav>
    {panel === 'files' && <>
      <div className="latex-sidebar-tools">
        {iconButton(s.newFile, 'file-code', () => onAction('create', folder ? `${folder}/` : ''), !canManage)}
        {iconButton(s.newDirectory, 'folder-plus', () => onAction('directory', folder ? `${folder}/` : ''), !canManage)}
        {iconButton(s.importAsset, 'folder-open', () => onImport(folder || undefined), !canManage)}
        {iconButton(s.renameFile, 'file', () => active && onAction('rename', active.relativePath, active.id), !canManage || !active)}
        {iconButton(s.deleteFile, 'close', () => active && onAction('delete', active.relativePath, active.id), !canDelete || !active)}
        {iconButton(s.setRoot, 'play', () => active && onRoot(active.id), disabled || !active || active.kind !== 'text' || !/\.(?:tex|ltx)$/i.test(active.relativePath))}
        {folder && <button type="button" className="latex-folder-target" title={folder} aria-label={s.root} onClick={() => setTarget('')}>/</button>}
      </div>
      <div className="file-tree">{tree.children.size ? rows(tree) : <p className="muted-empty">{s.noFiles}</p>}</div>
    </>}
    {panel === 'outline' && <>
      <div className="root-box"><span className="eyebrow">{s.root}</span>
        {index.rootCandidates.length ? index.rootCandidates.map((entry) => <button key={`${entry.fileId}:${entry.reason}`} type="button" onClick={() => onOpen(entry.fileId)} title={pathOf(entry.fileId)}>
          <V2Icon name="file-code" size={14} /><span>{pathOf(entry.fileId)}</span><small>{entry.reason === 'document' ? s.rootDocument : s.rootMagic}</small></button>) : <p>{s.noRoot}</p>}
      </div>
      {partial && <p className="index-partial">{s.indexPartial}</p>}
      <div className="outline-list">
        {index.sections.length ? index.sections.map((entry) => <button key={`${entry.fileId}:${entry.from}`} type="button" style={{ paddingInlineStart: 12 + Math.min(entry.level, 5) * 8 }}
          onClick={() => onOpen(entry.fileId, entry.from, entry.revision)} title={`${pathOf(entry.fileId)} · ${entry.title}`}><span>{entry.title || '—'}</span><small>{pathOf(entry.fileId)}</small></button>) : <p className="muted-empty">{s.noOutline}</p>}
        {index.labels.length > 0 && <div className="pane-label">{s.labels}</div>}
        {index.labels.map((entry) => <button key={`${entry.fileId}:${entry.from}`} type="button" onClick={() => onOpen(entry.fileId, entry.from, entry.revision)}><span>{entry.name}</span><small>{pathOf(entry.fileId)}</small></button>)}
      </div>
    </>}
    {panel === 'dependencies' && <>
      {partial && <p className="index-partial">{s.indexPartial}</p>}
      <div className="outline-list" data-testid="latex-dependency-list">
        {!rootId ? <p className="muted-empty">{s.selectMainFile}</p> : <>
          <div className="pane-label">{pathOf(rootId)}</div>
          {issues.length === 0 && !partial && <p className="muted-empty">{s.noDependencyIssues}</p>}
          {issues.slice(0, shownIssues).map((issue, i) => <button type="button" key={i}
            onClick={() => onOpen(issue.fileId, issue.from, issue.revision)} title={issue.name}>
            <span>{s[issue.kind]} · {issue.name}</span><small>{pathOf(issue.fileId)}</small>
          </button>)}
          {issues.length > shownIssues && <button type="button" onClick={() => setShownIssues(n => n + 40)}>{s.moreIssues} ({issues.length - shownIssues})</button>}
        </>}
      </div>
    </>}
    {panel === 'bib' && <>
      <div className="latex-bib-search"><input type="search" placeholder={s.bibSearch} aria-label={s.bibSearch} value={query} onChange={(event) => setQuery(event.target.value)} /></div>
      {partial && <p className="index-partial">{s.indexPartial}</p>}
      <div className="outline-list">
        {bib.length ? bib.map((entry) => <div className="latex-bib-row" key={`${entry.fileId}:${entry.from}`}>
          <button type="button" onClick={() => onOpen(entry.fileId, entry.from, entry.revision)} title={entry.key}><span>{entry.key}</span><small>{pathOf(entry.fileId)} · {entry.type}</small></button>
          {iconButton(s.cite, 'file-code', () => onCite(entry.key), !canCite)}
        </div>) : <p className="muted-empty">{s.noBib}</p>}
      </div>
    </>}
  </aside>
}
