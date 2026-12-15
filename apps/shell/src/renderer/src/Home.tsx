import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { flushSync } from 'react-dom'
import type {
  CSSProperties,
  DragEvent as ReactDragEvent,
  MouseEvent as ReactMouseEvent,
  PointerEvent as ReactPointerEvent,
  ReactElement,
  ReactNode,
} from 'react'
import {
  ArrowDown,
  ArrowUp,
  ChevronRight,
  Clock,
  FileText,
  Folder,
  FolderOpen,
  FolderPlus,
  FolderTree,
  ListFilter,
  MoreHorizontal,
  Plus,
  Search,
  Settings,
  Sparkles,
  Star,
  Tag,
  Upload,
  X,
} from 'lucide-react'
import appIcon from './assets/app-icon.png'
import { HomeLauncher } from './HomeLauncher'
import { ProjectDeliveryDialog } from './ProjectDeliveryDialog'
import { FormatCopyDialog } from './FormatCopyDialog'
import { continuationLabels, ProjectContinuityDialog, type ContinuityDialogMode } from './ProjectContinuityDialog'
import { markdownOrganizerLabels, MarkdownOrganizerDialog } from './MarkdownOrganizerDialog'
import type { ContinuityImportResult } from '../../shared/project-continuity'
import { KbAskPanel } from './KbAskPanel'
import {
  HomeMenuButton,
  LibraryTabs,
  StudioComposer,
  WorkspaceSwitcher,
  clipName,
  workspaceMenuItems,
  shortParent,
  useHomeDocks,
  useSlidingIndicator,
  withViewTransition,
  type CreateItem,
} from './HomeStudio'
import { useHomeAgentScope, type HomeWorkspace } from './home-agent-scope'
import { tHome } from './i18n/strings-home-studio'
import { FileBadge, moduleOfExt } from './file-badge'
import type {
  FolderEntry,
  FolderListing,
  FolderRoot,
  HomeApi,
  MoveConflictPolicy,
  RecentEntry,
  FileSearchHit,
  FileSearchPage,
} from '../../shared/home-api'
import type { IntegrationsApi } from '../../shared/integrations-api'
import { markText } from '../../shared/text-marks'
import {
  ConfirmDialog,
  ContextMenu,
  MenuPopover,
  ModalDialog,
  tV3Panel,
  type MenuEntry,
} from '@neuprose/ui'
import { visiblePageCount } from './counts'
import { useI18n } from './locale'
import type { I18n, StringKey } from './locale'
import { SettingsModal } from './SettingsModal'
import { UpdatePill, useUpdatePrompt } from './UpdateNotice'
import { UpdateDialog } from './UpdateDialog'
import { useAppUpdater } from './use-app-updater'
import type { SettingsTarget } from './SettingsModal'
import { OnboardingTour, type TourResult } from './OnboardingTour'
import { onFilesChanged } from './file-events'

import type { ProjectApi } from '@neuprose/project-store'

declare global {
  interface Window {
    aiOffice: HomeApi
    aiOfficeIntegrations?: IntegrationsApi

    projectApi?: ProjectApi
  }
}

const PAGE_SIZE = 50

const OPEN_LOCAL_EXTENSIONS =
  '.docx / .doc / .dot / .odt / .ott / .hwpx / .hwp / .xlsx / .xlsm / .xls / .csv / .tsv / .ods / .ots / .pptx / .odp / .otp / .pdf / .md / .tex'

const DRAG_PATHS_MIME = 'application/x-neuprose-paths'

const DRAG_EXPAND_DELAY_MS = 600

const TREE_STATE_KEY = 'home.folderTree'

const SIDEBAR_WIDTH_KEY = 'home.sidebarWidth'
const SIDEBAR_MIN_WIDTH = 180
const SIDEBAR_MAX_WIDTH = 480
const COMPANION_WIDTH_KEY = 'home.companionWidth'
const COMPANION_MIN_WIDTH = 280
const COMPANION_MAX_WIDTH = 680

function readSidebarWidth(): number | null {
  try {
    const n = Number(localStorage.getItem(SIDEBAR_WIDTH_KEY))
    return n >= SIDEBAR_MIN_WIDTH && n <= SIDEBAR_MAX_WIDTH ? n : null
  } catch {
    return null
  }
}

function readCompanionWidth(): number | null {
  try {
    const n = Number(localStorage.getItem(COMPANION_WIDTH_KEY))
    return n >= COMPANION_MIN_WIDTH && n <= COMPANION_MAX_WIDTH ? n : null
  } catch {
    return null
  }
}

function FolderGlyph({ size = 16, open = false }: { size?: number; open?: boolean }) {
  return open ? (
    <FolderOpen size={size} strokeWidth={1.75} aria-hidden="true" />
  ) : (
    <Folder size={size} strokeWidth={1.75} aria-hidden="true" />
  )
}

function ChevronGlyph({ open }: { open: boolean }) {
  return (
    <ChevronRight
      size={13}
      strokeWidth={1.75}
      aria-hidden="true"
      className={open ? 'tree-chevron-svg is-open' : 'tree-chevron-svg'}
    />
  )
}

type StudioEmptyIcon = 'file-text' | 'folder-open' | 'star' | 'search' | 'clock' | 'close'

function StudioIconGlyph({ name, size = 16, className }: { name: StudioEmptyIcon; size?: number; className?: string }) {
  const props = { size, strokeWidth: 1.75, className, 'aria-hidden': true as const }
  switch (name) {
    case 'folder-open':
      return <FolderOpen {...props} />
    case 'star':
      return <Star {...props} />
    case 'search':
      return <Search {...props} />
    case 'clock':
      return <Clock {...props} />
    case 'close':
      return <X {...props} />
    default:
      return <FileText {...props} />
  }
}

function formatModified(mtimeMs: number, i18n: I18n): string {
  const date = new Date(mtimeMs)
  const now = new Date()
  const startOfDay = (d: Date) => new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime()
  const days = Math.round((startOfDay(now) - startOfDay(date)) / 86400000)
  if (days <= 0) {
    return `${i18n.t('today')} · ${date.toLocaleTimeString(i18n.dateLocale, { hour: '2-digit', minute: '2-digit' })}`
  }
  if (days === 1) return i18n.t('yesterday')
  return date.toLocaleDateString(i18n.dateLocale, { month: 'short', day: 'numeric' })
}

function formatSize(bytes: number): string {
  if (bytes >= 1048576) return `${(bytes / 1048576).toFixed(1)} MB`
  return `${Math.max(1, Math.round(bytes / 1024))} KB`
}

function splitPath(path: string): string[] {
  return path.split(/[\\/]/).filter(Boolean)
}

function parentDir(path: string): string {
  const parts = splitPath(path)
  return parts[parts.length - 2] ?? ''
}

function dirOf(path: string): string {
  const cut = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'))
  if (cut < 0) return path

  const dir = path.slice(0, cut)
  return dir === '' || /^[A-Za-z]:$/.test(dir) ? path.slice(0, cut + 1) : dir
}

function isUnder(root: string, path: string): boolean {
  if (path === root) return true
  if (/[\\/]$/.test(root)) return path.startsWith(root)
  return path.startsWith(root + '/') || path.startsWith(root + '\\')
}

function fileName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path
}

function baseName(entry: RecentEntry): string {
  return entry.ext ? entry.name.slice(0, -(entry.ext.length + 1)) : entry.name
}

// A registered root has its own top-level branch. Rendering it again under an
// ancestor would mount two autoFocused create fields sharing one blur handler.
function treeChildren(listing: FolderListing | undefined, roots: readonly FolderRoot[]) {
  return listing?.folders.filter(child => !roots.some(root => root.path === child.path)) ?? []
}

function rootOf(path: string, roots: readonly FolderRoot[]): FolderRoot | null {
  let best: FolderRoot | null = null
  for (const root of roots) {
    if (isUnder(root.path, path) && (!best || root.path.length > best.path.length)) best = root
  }
  return best
}

/** Show the shortest distinguishing folder suffix for files with the same name. */
function distinctLocations(entries: readonly RecentEntry[]): Map<string, string> {
  const groups = new Map<string, string[]>()
  const labels = new Map<string, string>()
  for (const { name, path } of entries) {
    const key = name.toLowerCase()
    const group = groups.get(key)
    if (group) group.push(path)
    else groups.set(key, [path])
  }
  for (const paths of groups.values()) {
    if (paths.length < 2) continue
    const dirs = paths.map(path => splitPath(dirOf(path)))
    const maxDepth = Math.max(...dirs.map(parts => parts.length))
    for (let depth = 1; depth <= maxDepth; depth++) {
      const suffixes = dirs.map(parts => parts.slice(-depth).join(' / '))
      if (new Set(suffixes).size === paths.length || depth === maxDepth) {
        paths.forEach((path, i) => labels.set(path, suffixes[i]!))
        break
      }
    }
  }
  return labels
}

/** True when `child` is `parent` or lies inside it (separator- and, on Windows, case-insensitive). */
function containsPath(parent: string, child: string): boolean {
  const norm = (value: string) => {
    const x = value.replace(/[\\/]+/g, '/').replace(/\/$/, '')
    return /^[a-z]:\//i.test(x) ? x.toLowerCase() : x
  }
  const p = norm(parent)
  const c = norm(child)
  return c === p || c.startsWith(`${p}/`)
}

function owningWorkspace<T extends { directory: string; unavailable?: boolean }>(
  dir: string,
  workspaces: readonly T[],
): T | undefined {
  // Unreachable workspaces cannot own anything; the next reachable ancestor does.
  return workspaces
    .filter((ws) => !ws.unavailable && containsPath(ws.directory, dir))
    .sort((a, b) => b.directory.length - a.directory.length)[0]
}

function locationLabel(path: string, roots: readonly FolderRoot[]): string {
  const dir = dirOf(path)
  const root = rootOf(dir, roots)
  if (root) {
    if (dir === root.path) return root.name
    return splitPath(dir.slice(root.path.length)).join(' / ')
  }
  return parentDir(path)
}

function crumbsOf(root: FolderRoot, dir: string): Array<{ path: string; name: string }> {
  const crumbs = [{ path: root.path, name: root.name }]
  if (dir === root.path) return crumbs
  const sep = dir.includes('\\') && !dir.includes('/') ? '\\' : '/'
  let acc = root.path
  for (const part of splitPath(dir.slice(root.path.length))) {
    acc = `${acc}${sep}${part}`
    crumbs.push({ path: acc, name: part })
  }
  return crumbs
}

const FILTERS: { key: string; label: StringKey }[] = [
  { key: 'all', label: 'filterAll' },
  { key: 'docx', label: 'filterDocs' },
  { key: 'xlsx', label: 'filterSheets' },
  { key: 'pptx', label: 'filterSlides' },
  { key: 'pdf', label: 'filterPdf' },
  { key: 'md', label: 'filterMd' },
  { key: 'tex', label: 'filterLatex' },
]

const FILTER_FAMILY: Record<string, readonly string[]> = {
  docx: ['docx', 'doc', 'dot', 'odt', 'ott', 'hwpx', 'hwp'],
  xlsx: ['xlsx', 'xlsm', 'xls', 'csv', 'tsv', 'ods', 'ots'],
  pptx: ['pptx', 'ppt', 'odp', 'otp'],
  md: ['md', 'markdown', 'txt', 'json'],
}

function matchesFilter(entry: RecentEntry, filter: string): boolean {
  if (filter === 'all') return true
  return (FILTER_FAMILY[filter] ?? [filter]).includes(entry.ext)
}

function highlightText(text: string, needles: readonly string[]): ReactElement[] | string {
  const marks = markText(text, needles)
  if (!marks.some((m) => m.hit)) return text
  return marks.map((m, i) =>
    m.hit ? (
      <mark key={i} className="search-hit">
        {m.text}
      </mark>
    ) : (
      <span key={i}>{m.text}</span>
    ),
  )
}

interface TreeState {
  expanded: string[]

  root: string | null
}

function readTreeState(): TreeState {
  try {
    const raw = JSON.parse(localStorage.getItem(TREE_STATE_KEY) ?? 'null') as TreeState | null
    if (raw && Array.isArray(raw.expanded)) {
      return {
        expanded: raw.expanded.filter((p): p is string => typeof p === 'string'),
        root: typeof raw.root === 'string' ? raw.root : null,
      }
    }
  } catch {

  }
  return { expanded: [], root: null }
}

function writeTreeState(state: TreeState): void {
  try {
    localStorage.setItem(TREE_STATE_KEY, JSON.stringify(state))
  } catch {

  }
}

function useFolderListings() {
  const [listings, setListings] = useState<ReadonlyMap<string, FolderListing>>(new Map())
  const inflight = useRef(new Map<string, boolean>())

  const load = useCallback((dir: string, force = false) => {
    if (inflight.current.has(dir)) {
      if (force) inflight.current.set(dir, true)
      return
    }
    inflight.current.set(dir, false)
    void window.aiOffice
      .listFolder(dir)
      .then((listing) => {
        setListings((prev) => {
          const next = new Map(prev)
          next.set(dir, listing)
          return next
        })
      })
      .finally(() => {
        const again = inflight.current.get(dir)
        inflight.current.delete(dir)
        if (again) load(dir, true)
      })
  }, [])

  const invalidate = useCallback(
    (dirs: readonly string[]) => {
      setListings((prev) => {
        let changed = false
        const next = new Map(prev)
        for (const dir of dirs) {
          if (next.delete(dir)) changed = true
        }
        return changed ? next : prev
      })
      for (const dir of dirs) load(dir, true)
    },
    [load],
  )

  const reset = useCallback(() => setListings(new Map()), [])

  const tracked = useCallback(
    (dir: string) => listings.has(dir) || inflight.current.has(dir),
    [listings],
  )

  return { listings, load, invalidate, reset, tracked }
}

interface FolderPickerProps {
  roots: readonly FolderRoot[]

  currentDirs: ReadonlySet<string>

  movingDirs: readonly string[]
  count: number
  onCancel: () => void
  onPick: (dir: string) => void
  onError: (message: string) => void
}

function FolderPicker({
  roots,
  currentDirs,
  movingDirs,
  count,
  onCancel,
  onPick,
  onError,
}: FolderPickerProps) {
  const { t } = useI18n()
  const { listings, load } = useFolderListings()
  const [expanded, setExpanded] = useState<ReadonlySet<string>>(
    () => new Set(roots.map((r) => r.path)),
  )
  const [picked, setPicked] = useState<string | null>(null)
  const [query, setQuery] = useState('')
  const [creatingIn, setCreatingIn] = useState<string | null>(null)
  const [newName, setNewName] = useState('')

  useEffect(() => {
    for (const dir of expanded) load(dir)
  }, [expanded, load])

  const disabledDir = (dir: string) =>
    currentDirs.has(dir) ||
    movingDirs.some((m) => isUnder(m, dir)) ||
    rootOf(dir, roots)?.usable === false

  const creatingRef = useRef<{ parent: string; name: string } | null>(null)
  creatingRef.current = creatingIn ? { parent: creatingIn, name: newName } : null
  const commitCreate = async () => {
    const pending = creatingRef.current
    creatingRef.current = null
    setCreatingIn(null)
    setNewName('')
    const parent = pending?.parent
    const name = pending?.name.trim()
    if (!parent || !name) return
    const result = await window.aiOffice.createFolder(parent, name)
    if (!result.ok) {
      onError(result.error ?? t('renameFailed'))
      return
    }
    load(parent, true)
    setExpanded((prev) => new Set([...prev, parent]))
    if (result.path) setPicked(result.path)
  }

  const needle = query.trim().toLowerCase()
  const renderNode = (entry: { path: string; name: string }, depth: number): ReactElement => {
    const listing = listings.get(entry.path)
    const isOpen = expanded.has(entry.path)
    const children = treeChildren(listing, roots)
    const disabled = disabledDir(entry.path)
    const isCurrent = currentDirs.has(entry.path)
    return (
      <li key={entry.path}>
        <div
          className={`picker-row${picked === entry.path ? ' active' : ''}${disabled ? ' disabled' : ''}`}
          style={{ paddingLeft: 8 + depth * 16 }}
          role="treeitem"
          aria-selected={picked === entry.path}
          aria-expanded={children.length > 0 ? isOpen : undefined}
          onClick={() => {
            if (!disabled) setPicked(entry.path)
          }}
          onDoubleClick={() => {
            if (!disabled) onPick(entry.path)
          }}
        >
          <button
            type="button"
            className="tree-chevron"
            tabIndex={-1}
            aria-hidden="true"
            style={{ visibility: listing && children.length === 0 ? 'hidden' : undefined }}
            onClick={(e) => {
              e.stopPropagation()
              setExpanded((prev) => {
                const next = new Set(prev)
                if (next.has(entry.path)) next.delete(entry.path)
                else next.add(entry.path)
                return next
              })
            }}
          >
            <ChevronGlyph open={isOpen} />
          </button>
          <FolderGlyph open={isOpen} />
          <span className="picker-name">{entry.name}</span>
          {isCurrent && <span className="picker-current">{t('currentFolder')}</span>}
        </div>
        {isOpen && (
          <ul role="group">
            {children.map((child) => renderNode(child, depth + 1))}
            {creatingIn === entry.path && (
              <li>
                <div className="picker-row" style={{ paddingLeft: 8 + (depth + 1) * 16 }}>
                  <span className="tree-chevron" aria-hidden="true" />
                  <FolderGlyph />
                  <input
                    className="folder-rename-input inline"
                    autoFocus
                    placeholder={t('untitledFolder')}
                    value={newName}
                    onChange={(e) => setNewName(e.target.value)}
                    onBlur={() => void commitCreate()}
                    onKeyDown={(e) => {
                      e.stopPropagation()
                      if (e.nativeEvent.isComposing) return
                      if (e.key === 'Enter') void commitCreate()
                      if (e.key === 'Escape') {
                        setCreatingIn(null)
                        setNewName('')
                      }
                    }}
                  />
                </div>
              </li>
            )}
          </ul>
        )}
      </li>
    )
  }

  const renderSearch = (): ReactElement => {
    const hits: Array<{ path: string; name: string; rel: string }> = []
    for (const listing of listings.values()) {
      for (const f of listing.folders) {
        if (f.name.toLowerCase().includes(needle)) {
          hits.push({ path: f.path, name: f.name, rel: locationLabel(f.path + '/x', roots) })
        }
        if (!listings.has(f.path)) load(f.path)
      }
    }
    hits.sort((a, b) => a.name.localeCompare(b.name))
    if (hits.length === 0) return <p className="picker-empty">{t('noMatchingFolders')}</p>
    return (
      <ul role="tree">
        {hits.map((h) => {
          const disabled = disabledDir(h.path)
          return (
            <li key={h.path}>
              <div
                className={`picker-row${picked === h.path ? ' active' : ''}${disabled ? ' disabled' : ''}`}
                role="treeitem"
                aria-selected={picked === h.path}
                onClick={() => {
                  if (!disabled) setPicked(h.path)
                }}
                onDoubleClick={() => {
                  if (!disabled) onPick(h.path)
                }}
              >
                <span className="tree-chevron" aria-hidden="true" />
                <FolderGlyph />
                <span className="picker-name">{h.name}</span>
                <span className="picker-rel">{h.rel}</span>
              </div>
            </li>
          )
        })}
      </ul>
    )
  }

  return (
    <ModalDialog
      size="lg"
      title={t('moveToFolderTitle')}
      onClose={onCancel}
      leadingFooter={
        <button
          type="button"
          className="as-v2-btn"
          onClick={() => {
            const parent = picked ?? roots.find((r) => r.usable)?.path
            if (!parent) return
            setExpanded((prev) => new Set([...prev, parent]))
            setCreatingIn(parent)
            setNewName('')
          }}
        >
          <FolderPlus size={15} strokeWidth={1.75} aria-hidden="true" />
          <span>{t('newFolder')}</span>
        </button>
      }
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            disabled={!picked || disabledDir(picked)}
            onClick={() => {
              if (picked) onPick(picked)
            }}
          >
            {t('moveCount', { n: count })}
          </button>
        </>
      }
    >
      <div className="picker-search-wrap">
        <Search size={15} strokeWidth={1.75} aria-hidden="true" />
        <input
          className="picker-search"
          type="search"
          placeholder={t('searchFolders')}
          aria-label={t('searchFolders')}
          value={query}
          onChange={(e) => setQuery(e.target.value)}
        />
      </div>
      <div className="picker-tree">
        {needle ? (
          renderSearch()
        ) : (
          <ul role="tree">{roots.map((root) => renderNode(root, 0))}</ul>
        )}
      </div>
    </ModalDialog>
  )
}

interface ConflictPromptProps {
  names: string[]
  onChoose: (policy: MoveConflictPolicy) => void
}

function ConflictPrompt({ names, onChoose }: ConflictPromptProps) {
  const { t } = useI18n()
  return (
    <ModalDialog
      role="alertdialog"
      size="sm"
      title={t('conflictTitle')}
      description={
        names.length === 1
          ? t('conflictBodyOne', { name: names[0] })
          : t('conflictBodyMany', { n: names.length })
      }
      onClose={() => onChoose('skip')}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={() => onChoose('skip')}>
            {t('cancel')}
          </button>
          <button type="button" className="as-v2-btn" onClick={() => onChoose('keepBoth')}>
            {t('conflictKeepBoth')}
          </button>
          <button type="button" className="as-v2-btn is-danger" onClick={() => onChoose('replace')}>
            {t('conflictReplace')}
          </button>
        </>
      }
    >
      {names.length > 1 ? (
        <ul className="modal-file-list">
          {names.slice(0, 6).map((n) => (
            <li key={n}>{n}</li>
          ))}
          {names.length > 6 && <li>{t('deleteMoreCount', { n: names.length })}</li>}
        </ul>
      ) : null}
    </ModalDialog>
  )
}

interface GroupPickerProps {
  groups: readonly string[]
  count: number
  onCancel: () => void
  onPick: (group: string) => void
  onCreate: (name: string) => void
  onRemove: () => void
}

function GroupPicker({ groups, count, onCancel, onPick, onCreate, onRemove }: GroupPickerProps) {
  const { t } = useI18n()
  const [name, setName] = useState('')

  const create = () => {
    const trimmed = name.trim()
    if (!trimmed) return
    setName('')
    onCreate(trimmed)
  }

  return (
    <ModalDialog
      size="sm"
      title={t('moveToGroupTitle')}
      description={t('selectedCount', { n: count })}
      onClose={onCancel}
      leadingFooter={
        <button type="button" className="as-v2-btn" onClick={onRemove}>
          {t('removeFromGroup')}
        </button>
      }
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            disabled={!name.trim()}
            onClick={create}
          >
            {t('newGroup')}
          </button>
        </>
      }
    >
      {groups.length > 0 && (
        <ul className="group-picker-list">
          {groups.map((group) => (
            <li key={group}>
              <button
                type="button"
                className="group-picker-row"
                onClick={() => {
                  setName('')
                  onPick(group)
                }}
              >
                <Tag size={15} strokeWidth={1.75} aria-hidden="true" />
                <span className="group-picker-name">{group}</span>
              </button>
            </li>
          ))}
        </ul>
      )}
      <div className="group-picker-new">
        <input
          className="as-v2-input"
          autoFocus={groups.length === 0}
          placeholder={t('groupNamePlaceholder')}
          aria-label={t('groupNamePlaceholder')}
          value={name}
          onChange={(e) => setName(e.target.value)}
          onKeyDown={(e) => {
            if (e.nativeEvent.isComposing) return
            if (e.key === 'Enter') {
              e.preventDefault()
              create()
            }
          }}
        />
      </div>
    </ModalDialog>
  )
}

interface RenameModalState {
  kind: 'file' | 'folder'
  path: string
  initialBase: string
  ext?: string
}

function RenameDialog({
  target,
  onCancel,
  onSubmit,
}: {
  target: RenameModalState
  onCancel: () => void
  onSubmit: (nextBase: string) => void
}) {
  const { t } = useI18n()
  const [value, setValue] = useState(target.initialBase)
  const trimmed = value.trim()
  const canCommit = trimmed.length > 0 && trimmed !== target.initialBase

  const commit = () => {
    if (!trimmed) return
    if (trimmed === target.initialBase) {
      onCancel()
      return
    }
    onSubmit(trimmed)
  }

  return (
    <ModalDialog
      size="sm"
      title={t('rename')}
      description={target.kind === 'file' ? fileName(target.path) : target.initialBase}
      onClose={onCancel}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            disabled={!canCommit}
            onClick={commit}
          >
            {t('rename')}
          </button>
        </>
      }
    >
      <div className="home-rename-dialog-row">
        <input
          className="as-v2-input"
          autoFocus
          value={value}
          aria-label={t('rename')}
          onFocus={(e) => e.currentTarget.select()}
          onChange={(e) => setValue(e.target.value)}
          onKeyDown={(e) => {
            if (e.nativeEvent.isComposing) return
            if (e.key === 'Enter') {
              e.preventDefault()
              commit()
            }
          }}
        />
        {target.ext ? <span className="home-rename-ext">.{target.ext}</span> : null}
      </div>
    </ModalDialog>
  )
}

function SettingsTriggerButton({
  open,
  onClick,
}: {
  open: boolean
  onClick: () => void
}) {
  const { t } = useI18n()
  return (
    <div className="account-entry">
      <button
        type="button"
        className="studio-icon-btn account-btn"
        onClick={onClick}
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-label={t('settings')}
        title={t('settings')}
        data-tour="settings"
      >
        <Settings size={16} strokeWidth={1.75} aria-hidden="true" />
      </button>
    </div>
  )
}

function DropToOpenOverlay(): ReactElement | null {
  const [visible, setVisible] = useState(false)
  useEffect(() => {
    let depth = 0
    const hasFiles = (ev: DragEvent): boolean => ev.dataTransfer?.types.includes('Files') ?? false
    const onDragEnter = (ev: DragEvent) => {
      if (!hasFiles(ev)) return
      if (ev.target instanceof Element && ev.target.closest('.folder-panel, .asp-panel')) {
        depth = 0
        setVisible(false)
        return
      }
      depth += 1
      setVisible(true)
    }
    const onDragLeave = (ev: DragEvent) => {
      if (!hasFiles(ev)) return
      depth = Math.max(0, depth - 1)
      if (depth === 0) setVisible(false)
    }
    const onHide = () => {
      depth = 0
      setVisible(false)
    }
    window.addEventListener('dragenter', onDragEnter)
    window.addEventListener('dragleave', onDragLeave)
    window.addEventListener('drop', onHide, true)
    window.addEventListener('blur', onHide)
    return () => {
      window.removeEventListener('dragenter', onDragEnter)
      window.removeEventListener('dragleave', onDragLeave)
      window.removeEventListener('drop', onHide, true)
      window.removeEventListener('blur', onHide)
    }
  }, [])
  const { t } = useI18n()
  if (!visible) return null
  return (
    <div className="home-drop-overlay" aria-hidden="true">
      <div className="home-drop-card">
        <span className="home-drop-orb">
          <Upload size={26} strokeWidth={1.75} aria-hidden="true" />
        </span>
        <h2>{t('dropToOpenTitle')}</h2>
        <p>{OPEN_LOCAL_EXTENSIONS}</p>
      </div>
    </div>
  )
}

function FilterPills({ label, activeKey, layoutKey, children }: {
  label: string
  activeKey: string | null
  layoutKey: string
  children: ReactNode
}) {
  const ref = useRef<HTMLDivElement>(null)
  useSlidingIndicator(ref, '.filter-pill', '--pill', activeKey, layoutKey)
  return (
    <div ref={ref} className="filter-pills" role="tablist" aria-label={label}>
      <span className="filter-pill-indicator" aria-hidden="true" />
      {children}
    </div>
  )
}

export function Home() {
  const i18n = useI18n()
  const { t, lang } = i18n
  const [entries, setEntries] = useState<RecentEntry[]>([])
  const distinctPaths = useMemo(() => distinctLocations(entries), [entries])
  const [listTotal, setListTotal] = useState(0)
  const [navCounts, setNavCounts] = useState({ recent: 0, starred: 0 })
  const [loadingMore, setLoadingMore] = useState(false)
  const [sidebarWidth, setSidebarWidth] = useState(readSidebarWidth)
  const [sidebarResizing, setSidebarResizing] = useState(false)
  const folderDockRef = useRef<HTMLDivElement>(null)
  const [companionWidth, setCompanionWidth] = useState(readCompanionWidth)
  const [companionResizing, setCompanionResizing] = useState(false)
  const companionDockRef = useRef<HTMLDivElement>(null)
  const sidebarRef = useRef<HTMLElement>(null)
  const agentOrigin = useRef<HTMLElement | null>(null)
  const agentToggle = useRef<HTMLButtonElement>(null)
  const launchRef = useRef<HTMLElement>(null)
  const [searchRequested, setSearchRequested] = useState(false)
  const [tab, setTab] = useState<'home' | 'recent' | 'starred'>('home')
  const view = tab === 'home' ? 'recent' : tab
  const { folderDrawerOpen, companionOpen, setDock } = useHomeDocks()
  const {
    scope: agentScope,
    latest: latestAgentScope,
    run: runAgent,
    refreshAvailability,
  } = useHomeAgentScope()
  const [pendingWorkspaceId, setPendingWorkspaceId] = useState<string | null>(null)
  const panelDraftTarget = useRef<string | undefined>(undefined)
  const [handoff, setHandoff] = useState<{ text: string; nonce: number; autoRun: boolean } | null>(null)
  const [scopeMenuAnchor, setScopeMenuAnchor] = useState<HTMLElement | null>(null)
  const [settingsOpen, setSettingsOpen] = useState(false)
  const [settingsTarget, setSettingsTarget] = useState<SettingsTarget | null>(null)
  const openSettings = useCallback((to: SettingsTarget | null) => {
    setSettingsTarget(to)
    setSettingsOpen(true)
  }, [])
  const [tourOpen, setTourOpen] = useState(false)
  // True until we know the first-run tour will not show (or it has closed): the update dialog waits.
  const [tourPending, setTourPending] = useState(true)
  useEffect(() => {
    // First run only: wait for the Home entrance to settle so the tour lands on a finished layout.
    let alive = true
    let timer = 0
    window.aiOffice
      .onboardingSeen()
      .then((seen) => {
        if (!alive) return
        if (seen) setTourPending(false)
        else timer = window.setTimeout(() => setTourOpen(true), 600)
      })
      .catch(() => {
        if (alive) setTourPending(false)
      })
    return () => {
      alive = false
      window.clearTimeout(timer)
    }
  }, [])
  const closeTour = useCallback(
    (result: TourResult) => {
      setTourOpen(false)
      setTourPending(false)
      void window.aiOffice.setOnboardingSeen().catch(() => false)
      if (result === 'configure') openSettings({ section: 'aiModel' })
    },
    [openSettings],
  )
  const appUpdater = useAppUpdater()
  const updatePrompt = useUpdatePrompt(appUpdater, tourOpen || tourPending)
  const [filter, setFilter] = useState('all')
  const [starredGroups, setStarredGroups] = useState<string[]>([])
  const [groupFilter, setGroupFilter] = useState<string | null>(null)
  const [groupPicker, setGroupPicker] = useState<string[] | null>(null)
  const [searchQuery, setSearchQuery] = useState('')
  const [searchPage, setSearchPage] = useState<FileSearchPage | null>(null)
  useEffect(
    () =>
      window.aiOffice.onOpenSettings?.((target) => {
        if (target.section !== 'extensions') openSettings({ section: target.section })
      }),
    [openSettings],
  )
  const searchInputRef = useRef<HTMLInputElement>(null)
  const composingRef = useRef(false)
  const searchSeq = useRef(0)
  const searchActive = searchQuery.trim().length > 0

  const [fileSort, setFileSort] = useState<'recent' | 'oldest'>('recent')
  const [sortAnchorEl, setSortAnchorEl] = useState<HTMLElement | null>(null)
  const [filePopover, setFilePopover] = useState<{
    entry: RecentEntry
    context: 'global' | 'folder'
    anchorEl: HTMLElement
  } | null>(null)
  const [fileContextMenu, setFileContextMenu] = useState<{
    entry: RecentEntry
    context: 'global' | 'folder'
    x: number
    y: number
  } | null>(null)
  const [folderPopover, setFolderPopover] = useState<{
    entry: { path: string; name: string }
    where: 'tree' | 'table'
    rootEntry?: FolderRoot
    anchorEl: HTMLElement
  } | null>(null)
  const [folderContextMenu, setFolderContextMenu] = useState<{
    entry: { path: string; name: string }
    where: 'tree' | 'table'
    rootEntry?: FolderRoot
    x: number
    y: number
  } | null>(null)

  const [selected, setSelected] = useState<ReadonlySet<string>>(new Set())
  const [renameTarget, setRenameTarget] = useState<RenameModalState | null>(null)
  const [confirmDelete, setConfirmDelete] = useState<string[] | null>(null)
  const [confirmMissing, setConfirmMissing] = useState<RecentEntry | null>(null)
  const [errorAlert, setErrorAlert] = useState<string | null>(null)

  const [roots, setRoots] = useState<FolderRoot[]>([])
  const root = roots[0] ?? null
  const canMove = roots.some((r) => r.usable)
  const editableAt = (path: string) => rootOf(path, roots)?.usable !== false
  const [panelDrop, setPanelDrop] = useState(false)
  const [treeState] = useState(readTreeState)
  const [selectedFolder, setSelectedFolder] = useState<string | null>(null)
  const [expanded, setExpanded] = useState<ReadonlySet<string>>(() => new Set(treeState.expanded))
  const seededRoot = useRef<string | null>(null)
  const {
    listings,
    load: loadFolder,
    invalidate: invalidateFolders,
    reset: resetFolders,
    tracked: trackedFolder,
  } = useFolderListings()
  const [creating, setCreating] = useState<{ parent: string } | null>(null)
  const [newFolderName, setNewFolderName] = useState('')
  const [delivery, setDelivery] = useState<{ root: string; paths: string[] } | null>(null)
  const [formatCopy, setFormatCopy] = useState<{ root: string; path: string } | null>(null)
  const [continuity, setContinuity] = useState<ContinuityDialogMode | null>(null)
  const [markdownOrganizer, setMarkdownOrganizer] = useState<{ root: string; paths: string[] } | null>(null)
  const [confirmDeleteFolder, setConfirmDeleteFolder] = useState<string | null>(null)
  const [movePicker, setMovePicker] = useState<string[] | null>(null)
  const [conflict, setConflict] = useState<{ paths: string[]; targetDir: string } | null>(null)
  const [dropTarget, setDropTarget] = useState<string | null>(null)
  const dragExpandTimer = useRef<number | null>(null)

  const closeAllMenus = useCallback(() => {
    setSortAnchorEl(null)
    setFilePopover(null)
    setFileContextMenu(null)
    setFolderPopover(null)
    setFolderContextMenu(null)
  }, [])

  const hasAnyPopover =
    sortAnchorEl !== null || filePopover !== null || folderPopover !== null
  useEffect(() => {
    if (!hasAnyPopover) return
    const onScroll = (e: Event) => {
      const target = e.target as Element | null
      if (target?.closest?.('.as-v2-menu')) return
      setSortAnchorEl(null)
      setFilePopover(null)
      setFolderPopover(null)
    }
    window.addEventListener('scroll', onScroll, true)
    return () => window.removeEventListener('scroll', onScroll, true)
  }, [hasAnyPopover])

  const loadRoot = useCallback(() => {
    void window.aiOffice.folderRoots().then((next) => {
      setRoots((prev) => {
        if (prev[0] && prev[0].path !== next[0]?.path) {
          resetFolders()
          setSelectedFolder(null)
          setExpanded(new Set(next.map((r) => r.path)))
        } else if (prev.length > 0) {
          const known = new Set(prev.map((r) => r.path))
          const added = next.filter((r) => !known.has(r.path)).map((r) => r.path)
          if (added.length > 0) setExpanded((e) => new Set([...e, ...added]))
        }
        return next
      })
    })
  }, [resetFolders])

  useEffect(loadRoot, [loadRoot])

  useEffect(() => {
    if (root?.usable) writeTreeState({ expanded: [...expanded], root: root.path })
  }, [expanded, root])

  useEffect(() => {
    if (!root?.usable) return
    if (seededRoot.current !== root.path) {
      seededRoot.current = root.path
      if (treeState.root !== root.path) {
        setExpanded(new Set(roots.map((r) => r.path)))
        return
      }
    }
    for (const dir of expanded) loadFolder(dir)
  }, [root, roots, expanded, loadFolder, treeState])

  useEffect(() => {
    if (selectedFolder) loadFolder(selectedFolder)
  }, [selectedFolder, loadFolder])

  useEffect(() => {
    if (!selectedFolder || roots.length === 0) return
    const owner = rootOf(selectedFolder, roots)
    if (!owner?.readable) {
      setSelectedFolder(null)
      return
    }
    if (listings.get(selectedFolder)?.missing) {
      setSelectedFolder(selectedFolder === owner.path ? null : dirOf(selectedFolder))
    }
  }, [roots, selectedFolder, listings])

  useEffect(() => {
    return window.aiOffice.onFolderChanged((dirs) => {
      invalidateFolders(dirs.filter(trackedFolder))
    })
  }, [invalidateFolders, trackedFolder])

  const requestSeq = useRef(0)
  const entriesLen = useRef(0)
  entriesLen.current = entries.length

  const reload = (keepCount: boolean) => {
    const seq = ++requestSeq.current
    const ext = filter === 'all' ? undefined : filter
    const group = view === 'starred' && groupFilter ? groupFilter : undefined
    const limit = keepCount ? Math.max(entriesLen.current, PAGE_SIZE) : PAGE_SIZE
    const updateCount = (key: 'recent' | 'starred', count: number) => {
      setNavCounts((prev) => prev[key] === count ? prev : { ...prev, [key]: count })
    }
    const primary = view === 'recent' ? window.aiOffice.recents : window.aiOffice.starred
    const secondary = view === 'recent' ? window.aiOffice.starred : window.aiOffice.recents
    void primary({ offset: 0, limit, ext, group }).then((page) => {
      if (seq !== requestSeq.current) return
      setEntries(page.entries)
      setListTotal(page.total)
      updateCount(view, visiblePageCount(page))
    })
    void secondary({ offset: 0, limit: 0, ext }).then((page) => {
      if (seq !== requestSeq.current) return
      updateCount(view === 'recent' ? 'starred' : 'recent', visiblePageCount(page))
    })
    void window.aiOffice.starredGroups().then((groups) => {
      if (seq !== requestSeq.current) return
      setStarredGroups((prev) =>
        prev.length === groups.length && prev.every((name, i) => name === groups[i]) ? prev : groups,
      )
      setGroupFilter((cur) => (cur && !groups.includes(cur) ? null : cur))
    })
  }
  const reloadRef = useRef(reload)
  reloadRef.current = reload

  const refresh = () => {
    reloadRef.current(true)
    loadRoot()
    invalidateFolders([...listings.keys()])
  }
  const refreshRef = useRef(refresh)
  refreshRef.current = refresh

  useEffect(() => {
    reloadRef.current(false)
  }, [view, filter, groupFilter])

  const q = searchQuery.trim()
  useEffect(() => {
    if (!q) {
      searchSeq.current++
      setSearchPage(null)
      return
    }
    let timer = 0
    const run = () => {
      if (composingRef.current) {
        timer = window.setTimeout(run, 150)
        return
      }
      const seq = ++searchSeq.current
      const ext = filter === 'all' ? undefined : filter
      void window.aiOffice.searchFiles({ q, ext, limit: 100 }).then((page) => {
        if (seq !== searchSeq.current) return
        setSearchPage(page)
        if (page.index.pending > 0 || page.index.scanning) timer = window.setTimeout(run, 1500)
      })
    }
    timer = window.setTimeout(run, 150)
    return () => {
      // Invalidate in-flight results before the next debounced search can start.
      searchSeq.current++
      window.clearTimeout(timer)
    }
  }, [q, filter])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.altKey || event.shiftKey) return
      if (event.key !== 'f' && event.key !== 'p') return
      if (event.defaultPrevented || event.isComposing || document.querySelector('[aria-modal="true"]')) return
      // A fresh profile has no library chrome, but its default save folder can still be searched.
      if (launchRef.current && !searchInputRef.current) {
        flushSync(() => setSearchRequested(true))
      }
      const input = searchInputRef.current
      if (!input) return
      event.preventDefault()
      input.focus()
      input.select()
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [])

  function openAgent(origin: HTMLElement | null) {
    agentOrigin.current = origin ?? launchRef.current?.querySelector<HTMLElement>('[data-tour="create"]') ?? null
    setDock('agent', true)
    requestAnimationFrame(() => {
      companionDockRef.current?.querySelector<HTMLTextAreaElement>('textarea.asp-input')?.focus({ preventScroll: true })
    })
  }

  function closeAgent() {
    setDock('agent', false)
    const origin = agentOrigin.current
    agentOrigin.current = null
    const target = origin?.isConnected && !origin.closest('[hidden]') ? origin : agentToggle.current
    target?.focus({ preventScroll: true })
  }

  useEffect(() => {
    const onFocus = () => refreshRef.current()
    window.addEventListener('focus', onFocus)
    return () => window.removeEventListener('focus', onFocus)
  }, [])

  useEffect(() => onFilesChanged(() => refreshRef.current()), [])

  useEffect(() => window.aiOffice.onRecentsChanged?.(() => refreshRef.current()), [])

  const hasMore = entries.length < listTotal

  const loadMore = () => {
    if (loadingMore || !hasMore) return
    setLoadingMore(true)
    const seq = requestSeq.current
    const ext = filter === 'all' ? undefined : filter
    const api = view === 'recent' ? window.aiOffice.recents : window.aiOffice.starred
    void api({ offset: entriesLen.current, limit: PAGE_SIZE, ext }).then((page) => {
      setLoadingMore(false)
      if (seq !== requestSeq.current) return
      setEntries((prev) => [...prev, ...page.entries])
      setListTotal(page.total)
    })
  }
  const loadMoreRef = useRef(loadMore)
  loadMoreRef.current = loadMore

  useEffect(() => {
    if (fileSort === 'oldest' && hasMore) loadMoreRef.current()
  }, [fileSort, hasMore, entries.length])

  const sentinelRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    const el = sentinelRef.current
    if (!el) return
    const observer = new IntersectionObserver(
      (records) => {
        if (records.some((r) => r.isIntersecting)) loadMoreRef.current()
      },
      { rootMargin: '240px' },
    )
    observer.observe(el)
    return () => observer.disconnect()
  }, [hasMore, entries.length])

  const renderModifiedHeader = () => (
    <div className="file-col-sort">
      <button
        type="button"
        className="file-col-sort-btn"
        aria-haspopup="menu"
        aria-expanded={sortAnchorEl !== null}
        onClick={(e) => {
          const trigger = e.currentTarget
          setFilePopover(null)
          setFileContextMenu(null)
          setFolderPopover(null)
          setFolderContextMenu(null)
          setSortAnchorEl((prev) => (prev === trigger ? null : trigger))
        }}
      >
        <span>{t('colModified')}</span>
        {fileSort === 'oldest' ? (
          <ArrowUp size={12} strokeWidth={1.75} aria-hidden="true" />
        ) : (
          <ArrowDown size={12} strokeWidth={1.75} aria-hidden="true" />
        )}
      </button>
    </div>
  )

  const selectedPaths = entries.filter((e) => selected.has(e.path)).map((e) => e.path)
  const allSelected = entries.length > 0 && selectedPaths.length === entries.length

  const folderListing = selectedFolder ? listings.get(selectedFolder) : undefined
  const folderFiles = (folderListing?.files ?? []).filter((e) => matchesFilter(e, filter))
  const folderSubfolders = folderListing?.folders ?? []
  const folderSelectedPaths = folderFiles.filter((e) => selected.has(e.path)).map((e) => e.path)
  const folderAllSelected =
    folderFiles.length > 0 && folderSelectedPaths.length === folderFiles.length

  const changeView = (next: typeof tab) => {
    setTab(next)
    setSearchQuery('')
    setSearchRequested(false)
    launchRef.current?.parentElement?.scrollTo(0, 0)
    setSelectedFolder(null)
    setSelected(new Set())
    closeAllMenus()
    setGroupFilter(null)
  }

  const changeFilter = (key: string) => {
    setFilter(key)
    setSelected(new Set())
    closeAllMenus()
  }

  const changeGroupFilter = (group: string | null) => {
    setGroupFilter(group)
    setSelected(new Set())
    closeAllMenus()
  }

  /**
   * @param follow When true (user browsing), the Agent follows into the workspace that owns `dir`, so the
   * header, switcher and conversation never describe different folders. Pass false when the runtime has
   * just bound the folder itself.
   */
  const selectFolder = (dir: string, follow = true) => {
    setScopeMenuAnchor(null)
    setSearchRequested(false)
    setSelectedFolder(dir)
    setSearchQuery('')
    setSelected(new Set())
    closeAllMenus()
    if (!follow) return
    const scope = latestAgentScope()
    // The deepest workspace containing the folder owns it; browsing a plain subfolder of the current
    // workspace therefore never switches.
    const owner = owningWorkspace(dir, scope.workspaces)
    if (owner && !owner.unavailable && scope.current?.id !== owner.id) {
      setPendingWorkspaceId(owner.id)
      void runAgent({ type: 'workspace.select', projectWorkspaceId: owner.id, view: 'workspace' })
        .catch(reportError)
        .finally(() => setPendingWorkspaceId((id) => (id === owner.id ? null : id)))
    }
  }

  const reportError = (error: unknown) =>
    setErrorAlert(error instanceof Error ? error.message : String(error))

  /** Shows a folder that the Agent runtime just bound, morphing from Home into the folder view. */
  const showWorkspaceFolder = async (directory: string) => {
    const nextRoots = await window.aiOffice.folderRoots()
    const inTree = rootOf(directory, nextRoots)?.readable === true
    withViewTransition(() =>
      flushSync(() => {
        setRoots(nextRoots)
        if (inTree) {
          setExpanded((previous) => new Set(previous).add(directory))
          selectFolder(directory, false)
          setDock('tree', true)
        }
      }),
    )
  }

  const openProjectFolder = async () => {
    try {
      const snapshot = await runAgent({ type: 'workspace.create' })
      const folder = snapshot?.workspaces?.find(item => item.projectWorkspaceId === snapshot.projectWorkspaceId)
      if (!folder) return
      await showWorkspaceFolder(folder.directory)
    } catch (error) {
      reportError(error)
    }
  }

  const enterWorkspace = async (workspace: HomeWorkspace) => {
    setPendingWorkspaceId(workspace.id)
    try {
      await runAgent({ type: 'workspace.select', projectWorkspaceId: workspace.id, view: 'workspace' })
      await showWorkspaceFolder(workspace.directory)
    } catch (error) {
      reportError(error)
    } finally {
      setPendingWorkspaceId(null)
    }
  }

  const relinkWorkspace = async (workspace: HomeWorkspace) => {
    setPendingWorkspaceId(workspace.id)
    try {
      await runAgent({ type: 'workspace.relink', projectWorkspaceId: workspace.id })
      // Relink keeps the workspace id, so availability must be re-read explicitly.
      await refreshAvailability()
      const relinked = latestAgentScope().workspaces.find((ws) => ws.id === workspace.id)
      if (relinked && !relinked.unavailable) await enterWorkspace(relinked)
    } catch (error) {
      reportError(error)
    } finally {
      setPendingWorkspaceId(null)
    }
  }

  const leaveWorkspace = async () => {
    try {
      await runAgent({ type: 'workspace.select', view: 'document' })
      withViewTransition(() => flushSync(() => setSelectedFolder(null)))
    } catch (error) {
      reportError(error)
    }
  }

  /** Back to the Home overview. The Agent keeps its current folder and conversation. */
  const goHome = () => withViewTransition(() => flushSync(() => changeView('home')))

  const submitHomePrompt = (text: string) => {
    setDock('agent', true)
    setHandoff((previous) => ({ text, nonce: (previous?.nonce ?? 0) + 1, autoRun: true }))
  }

  function pasteFolderFiles(data: DataTransfer, text: string) {
    const scope = latestAgentScope()
    const panel = companionDockRef.current?.querySelector<HTMLElement>('.asp-panel')
    const input = panel?.querySelector<HTMLTextAreaElement>('textarea.asp-input')
    if (!panel || !input || !window.agentRuntime || pendingWorkspaceId || !scope.current || scope.current.unavailable ||
        !scope.draftTarget || scope.draftTarget !== agentScope.draftTarget || scope.draftTarget !== panelDraftTarget.current) {
      setErrorAlert(tV3Panel(lang, 'agentAttachUnavailable'))
      return false
    }
    // The mounted panel handles files synchronously. Text belongs to the folder draft, not a second native insertion.
    const paste = new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true })
    if (panel.dispatchEvent(paste)) {
      setErrorAlert(tV3Panel(lang, 'agentAttachReadError'))
      return false
    }
    const draft = [input.value, text].filter(Boolean).join('\n')
    setHandoff(previous => ({ text: draft, nonce: (previous?.nonce ?? 0) + 1, autoRun: false }))
    openAgent(null)
    return true
  }

  const workspaceMenuProps = {
    lang,
    scope: agentScope,
    onOpenFolder: () => void openProjectFolder(),
    onSelect: (workspace: HomeWorkspace) => void enterWorkspace(workspace),
    onRelink: (workspace: HomeWorkspace) => void relinkWorkspace(workspace),
    onLeave: () => void leaveWorkspace(),
    onImport: () => setContinuity({ mode: 'import' }),
  }

  const openContinuedProject = async ({ workspace, conversationId }: ContinuityImportResult) => {
    await window.aiOffice.continuityOpen(workspace.projectWorkspaceId, conversationId)
    setRoots(await window.aiOffice.folderRoots())
    setExpanded(previous => new Set(previous).add(workspace.directory))
    selectFolder(workspace.directory)
    setDock('tree', true)
    setDock('agent', true)
    setContinuity(null)
  }

  const toggleExpanded = (dir: string) => {
    setExpanded((prev) => {
      const next = new Set(prev)
      if (next.has(dir)) next.delete(dir)
      else next.add(dir)
      return next
    })
  }

  const expandTo = (dir: string) => {
    const owner = rootOf(dir, roots)
    if (!owner) return
    setExpanded((prev) => {
      const next = new Set(prev)
      for (const crumb of crumbsOf(owner, dir)) next.add(crumb.path)
      return next
    })
  }

  const toggleSelect = (path: string, on: boolean) => {
    setSelected((prev) => {
      const next = new Set(prev)
      if (on) next.add(path)
      else next.delete(path)
      return next
    })
  }

  const toggleSelectAll = () => {
    setSelected(allSelected ? new Set() : new Set(entries.map((e) => e.path)))
  }

  const toggleSelectAllFolder = () => {
    setSelected(folderAllSelected ? new Set() : new Set(folderFiles.map((e) => e.path)))
  }

  const toggleStar = (path: string) => {
    void window.aiOffice.toggleStar(path).then(refresh)
  }

  const removeRecent = (paths: string[]) => {
    closeAllMenus()
    setSelected(new Set())
    void window.aiOffice.removeRecent(paths).then(refresh)
  }

  const unstarSelected = (paths: string[]) => {
    closeAllMenus()
    setSelected(new Set())
    void window.aiOffice.unstarPaths(paths).then(refresh)
  }

  const assignGroup = (paths: string[], group: string | null) => {
    setGroupPicker(null)
    closeAllMenus()
    void window.aiOffice.setStarredGroup(paths, group).then(refresh)
  }

  const deleteFiles = (paths: string[]) => {
    closeAllMenus()
    setConfirmDelete(paths)
  }

  const confirmDeleteNow = () => {
    const paths = confirmDelete ?? []
    setConfirmDelete(null)
    setSelected(new Set())
    void window.aiOffice.deleteFiles(paths).then(refresh)
  }

  const duplicateFile = (path: string) => {
    closeAllMenus()
    void window.aiOffice.duplicateFile(path).then(refresh)
  }

  const startRename = (entry: RecentEntry) => {
    closeAllMenus()
    setRenameTarget({
      kind: 'file',
      path: entry.path,
      initialBase: baseName(entry),
      ext: entry.ext || undefined,
    })
  }

  const startCreateFolder = (parent: string) => {
    closeAllMenus()
    expandTo(parent)
    setCreating({ parent })
    setNewFolderName('')
  }

  const creatingFolderRef = useRef<{ parent: string; name: string } | null>(null)
  creatingFolderRef.current = creating ? { parent: creating.parent, name: newFolderName } : null

  const commitCreateFolder = async () => {
    const pending = creatingFolderRef.current
    creatingFolderRef.current = null
    const name = pending?.name.trim()
    setCreating(null)
    setNewFolderName('')
    if (!pending || !name) return
    const result = await window.aiOffice.createFolder(pending.parent, name)
    if (!result.ok) {
      setErrorAlert(result.error ?? t('renameFailed'))
      return
    }
    invalidateFolders([pending.parent])
  }

  const startRenameFolder = (entry: { path: string; name: string }) => {
    closeAllMenus()
    setRenameTarget({
      kind: 'folder',
      path: entry.path,
      initialBase: entry.name,
    })
  }

  const submitRenameDialog = async (nextBase: string) => {
    const target = renameTarget
    setRenameTarget(null)
    if (!target) return
    if (target.kind === 'file') {
      const newName = target.ext ? `${nextBase}.${target.ext}` : nextBase
      const result = await window.aiOffice.renameFile(target.path, newName)
      if (!result.ok) setErrorAlert(result.error ?? t('renameFailed'))
      refresh()
      return
    }
    const result = await window.aiOffice.renameFolder(target.path, nextBase)
    if (!result.ok) {
      setErrorAlert(result.error ?? t('renameFailed'))
      return
    }
    if (result.path) {
      const renamed = result.path
      const rebase = (p: string) =>
        p === target.path || isUnder(target.path, p) ? renamed + p.slice(target.path.length) : p
      setExpanded((prev) => new Set([...prev].map(rebase)))
      if (selectedFolder) setSelectedFolder(rebase(selectedFolder))
    }
    refresh()
  }

  const confirmDeleteFolderNow = async () => {
    const dir = confirmDeleteFolder
    setConfirmDeleteFolder(null)
    if (!dir) return
    await window.aiOffice.deleteFolder(dir)
    if (selectedFolder && (selectedFolder === dir || isUnder(dir, selectedFolder))) {
      setSelectedFolder(dirOf(dir))
    }
    refresh()
  }

  const startMove = (paths: string[]) => {
    closeAllMenus()
    if (paths.length > 0) setMovePicker(paths)
  }

  const doMove = async (paths: string[], targetDir: string, policy: MoveConflictPolicy) => {
    setMovePicker(null)
    setConflict(null)
    setSelected(new Set())
    const result = await window.aiOffice.movePaths(paths, targetDir, policy)
    if (result.moved.length > 0 && selectedFolder) {
      for (const { from, to } of result.moved) {
        if (selectedFolder === from || isUnder(from, selectedFolder)) {
          setSelectedFolder(to + selectedFolder.slice(from.length))
        }
      }
    }
    refresh()
    if (result.failed.length > 0) setErrorAlert(result.failed[0].error)
    if (result.conflicts.length > 0) setConflict({ paths: result.conflicts, targetDir })
  }

  const buildFileMenuItems = (entry: RecentEntry, context: 'global' | 'folder'): MenuEntry[] => {
    const editable = editableAt(entry.path)
    const canDelete =
      context === 'folder' ? folderSelectedPaths.length === 0 : selectedPaths.length === 0
    const items: MenuEntry[] = [
      {
        id: 'open',
        label: t('open'),
        icon: 'file',
        onSelect: () => void window.aiOffice.openPath(entry.path),
      },
      {
        id: 'reveal',
        label: t('revealInFolder'),
        icon: 'folder-open',
        onSelect: () => void window.aiOffice.revealPath(entry.path),
      },
      {
        id: 'copy-path',
        label: t('copyPath'),
        icon: 'copy',
        onSelect: () => void navigator.clipboard.writeText(entry.path),
      },
    ]

    const workspace = context === 'folder' && rootOf(entry.path, roots)
    if (workspace && !entry.missing && /\.(?:md|markdown|docx|tex)$/i.test(entry.path)) {
      items.push({ id: 'format-copy', label: tV3Panel(lang, 'formatCopy'), icon: 'duplicate', ariaHasPopup: 'dialog',
        onSelect: () => setFormatCopy({ root: workspace.path, path: entry.path.slice(workspace.path.replace(/[\\/]+$/, '').length + 1).replaceAll('\\', '/') }) })
    }
    if (canMove && editable && !entry.missing) {
      items.push(
        { type: 'separator', id: 'sep-move' },
        {
          id: 'move',
          label: t('moveToFolder'),
          icon: 'folder',
          ariaHasPopup: 'dialog',
          onSelect: () => startMove([entry.path]),
        },
      )
    }

    if (editable) {
      items.push(
        { type: 'separator', id: 'sep-edit' },
        {
          id: 'rename',
          label: `${t('rename')}…`,
          icon: 'rename',
          ariaHasPopup: 'dialog',
          onSelect: () => startRename(entry),
        },
        {
          id: 'duplicate',
          label: t('duplicate'),
          icon: 'duplicate',
          onSelect: () => duplicateFile(entry.path),
        },
      )
    }

    if (entry.starred) {
      items.push(
        { type: 'separator', id: 'sep-group' },
        {
          id: 'group',
          label: t('moveToGroup'),
          icon: 'tag',
          ariaHasPopup: 'dialog',
          onSelect: () => setGroupPicker([entry.path]),
        },
      )
    }

    if (canDelete && (context === 'global' || editable)) {
      items.push({ type: 'separator', id: 'sep-delete' })
      if (context === 'global') {
        if (view === 'starred') {
          items.push({
            id: 'unstar',
            label: t('unstar'),
            icon: 'star',
            onSelect: () => unstarSelected([entry.path]),
          })
        } else {
          items.push({
            id: 'remove-recent',
            label: t('removeFromList'),
            icon: 'close',
            onSelect: () => removeRecent([entry.path]),
          })
        }
      }
      if (editable) {
        items.push({
          id: 'delete',
          label: t('deleteFiles'),
          icon: 'trash',
          danger: true,
          ariaHasPopup: 'dialog',
          onSelect: () => deleteFiles([entry.path]),
        })
      }
    }

    return items
  }

  const buildFolderMenuItems = (
    entry: { path: string; name: string },
    where: 'tree' | 'table',
    rootEntry?: FolderRoot,
  ): MenuEntry[] => {
    const editable = editableAt(entry.path)
    const items: MenuEntry[] = []

    if (where === 'table') {
      items.push({
        id: 'open',
        label: t('open'),
        icon: 'folder-open',
        onSelect: () => {
          expandTo(entry.path)
          selectFolder(entry.path)
        },
      })
    } else if (editable) {
      items.push({
        id: 'new-subfolder',
        label: t('newSubfolder'),
        icon: 'folder-plus',
        onSelect: () => startCreateFolder(entry.path),
      })
    }

    if (!rootEntry && editable) {
      items.push(
        {
          id: 'rename',
          label: `${t('rename')}…`,
          icon: 'rename',
          ariaHasPopup: 'dialog',
          onSelect: () => startRenameFolder(entry),
        },
        {
          id: 'move',
          label: t('moveToFolder'),
          icon: 'folder',
          ariaHasPopup: 'dialog',
          onSelect: () => startMove([entry.path]),
        },
      )
    }

    if (rootEntry?.readable ?? true) {
      items.push({
        id: 'reveal',
        label: t('revealInFolder'),
        icon: 'external-link',
        onSelect: () => void window.aiOffice.revealPath(entry.path),
      })
    }

    if (!rootEntry && editable) {
      items.push(
        { type: 'separator', id: 'sep-del' },
        {
          id: 'delete-folder',
          label: t('deleteFolder'),
          icon: 'trash',
          danger: true,
          ariaHasPopup: 'dialog',
          onSelect: () => setConfirmDeleteFolder(entry.path),
        },
      )
    }

    if (rootEntry?.removable) {
      items.push(
        { type: 'separator', id: 'sep-root' },
        {
          id: 'remove-root',
          label: t('removeFolderRoot'),
          icon: 'close',
          onSelect: () => removeFolderRoot(entry.path),
        },
      )
    }

    return items
  }

  const dragPathsFor = (path: string, context: 'global' | 'folder'): string[] => {
    const pool = context === 'folder' ? folderSelectedPaths : selectedPaths
    return pool.includes(path) ? pool : [path]
  }

  const onRowDragStart = (event: ReactDragEvent, paths: string[]) => {
    event.dataTransfer.setData(DRAG_PATHS_MIME, JSON.stringify(paths))
    event.dataTransfer.effectAllowed = 'move'
    closeAllMenus()
  }

  const readDragPaths = (event: ReactDragEvent): string[] => {
    try {
      const raw = JSON.parse(event.dataTransfer.getData(DRAG_PATHS_MIME)) as unknown
      return Array.isArray(raw) ? raw.filter((p): p is string => typeof p === 'string') : []
    } catch {
      return []
    }
  }

  const clearDragExpand = () => {
    if (dragExpandTimer.current !== null) {
      window.clearTimeout(dragExpandTimer.current)
      dragExpandTimer.current = null
    }
  }

  const folderDropProps = (dir: string, { autoExpand }: { autoExpand: boolean }) => ({
    onDragOver: (event: ReactDragEvent) => {
      if (rootOf(dir, roots)?.usable === false) return
      if (!event.dataTransfer.types.includes(DRAG_PATHS_MIME)) return
      event.preventDefault()
      event.dataTransfer.dropEffect = 'move'
      if (dropTarget !== dir) {
        setDropTarget(dir)
        clearDragExpand()
        if (autoExpand && !expanded.has(dir)) {
          dragExpandTimer.current = window.setTimeout(() => {
            setExpanded((prev) => new Set([...prev, dir]))
          }, DRAG_EXPAND_DELAY_MS)
        }
      }
    },
    onDragLeave: (event: ReactDragEvent) => {
      if (event.currentTarget.contains(event.relatedTarget as Node | null)) return
      if (dropTarget === dir) setDropTarget(null)
      clearDragExpand()
    },
    onDrop: (event: ReactDragEvent) => {
      event.preventDefault()
      setDropTarget(null)
      clearDragExpand()
      const paths = readDragPaths(event).filter((p) => p !== dir && !isUnder(p, dir))
      if (paths.length > 0) void doMove(paths, dir, 'ask')
    },
  })

  const newFileOpts = selectedFolder ? { dir: selectedFolder } : undefined
  const cannotCreateInSelectedFolder = !!selectedFolder && rootOf(selectedFolder, roots)?.usable !== true

  const NEW_ITEMS: CreateItem[] = [
    { ext: 'docx', moduleId: 'docs', title: t('newDoc'), action: () => window.aiOffice.newDoc(newFileOpts) },
    { ext: 'pptx', moduleId: 'slides', title: t('newSlide'), action: () => window.aiOffice.newSlide(newFileOpts) },
    { ext: 'xlsx', moduleId: 'sheets', title: t('newSheet'), action: () => window.aiOffice.newSheet(newFileOpts) },
    { ext: 'md', moduleId: 'markdown', title: t('newMarkdown'), action: () => window.aiOffice.newMarkdown(newFileOpts) },
    { ext: 'tex', moduleId: 'latex', title: t('newLatex'), action: () => window.aiOffice.newLatex(newFileOpts) },
    { ext: 'pdf', moduleId: 'pdf', title: t('newPdf'), action: () => window.aiOffice.newPdf(newFileOpts) },
  ]

  function renderFolderCreates() {
    return (
      <div className="studio-compact-creates">
        {NEW_ITEMS.map((item) => (
          <button
            type="button"
            key={item.ext}
            className="studio-compact-chip"
            data-module={item.moduleId}
            data-tip={item.title}
            disabled={cannotCreateInSelectedFolder}
            onClick={() => void item.action()}
          >
            <span className="studio-chip-emblem" data-module={item.moduleId}>
              <FileBadge ext={item.ext} size={15} />
            </span>
            <span className="studio-chip-label">{item.title}</span>
          </button>
        ))}
        <button
          type="button"
          className="studio-compact-chip is-open-local"
          onClick={() => void window.aiOffice.browse()}
          data-tip={`${t('openLocal')} · ${OPEN_LOCAL_EXTENSIONS}`}
        >
          <FolderOpen size={15} strokeWidth={1.75} aria-hidden="true" />
          <span className="studio-chip-label">{t('openLocal')}</span>
        </button>
      </div>
    )
  }

  const addFolderRoot = () => {
    void window.aiOffice.addFolderRoot().then((added) => {
      if (added) loadRoot()
    })
  }

  const removeFolderRoot = (path: string) => {
    closeAllMenus()
    if (selectedFolder && isUnder(path, selectedFolder)) setSelectedFolder(null)
    setExpanded((prev) => new Set([...prev].filter((dir) => !isUnder(path, dir))))
    void window.aiOffice.removeFolderRoot(path).then(loadRoot)
  }

  const panelDropProps = {
    onDragOver: (event: ReactDragEvent) => {
      if (!event.dataTransfer.types.includes('Files')) return
      event.preventDefault()
      event.dataTransfer.dropEffect = selectedFolder ? 'copy' : 'link'
      if (!panelDrop) setPanelDrop(true)
    },
    onDragLeave: (event: ReactDragEvent) => {
      if (event.currentTarget.contains(event.relatedTarget as Node | null)) return
      setPanelDrop(false)
    },
    onDrop: (event: ReactDragEvent) => {
      if (!event.dataTransfer.types.includes('Files')) return
      event.preventDefault()
      setPanelDrop(false)
      const paths = Array.from(event.dataTransfer.files)
        .map((file) => window.aiOffice.pathForFile(file))
        .filter(Boolean)
      if (paths.length === 0) return
      void window.aiOffice.dropFolderRoots(paths, selectedFolder ?? undefined).then((added) => {
        if (added.length > 0) loadRoot()
      })
    },
  }

  const isFolderPopoverOpen = (where: 'tree' | 'table', path: string) =>
    folderPopover?.where === where && folderPopover.entry.path === path

  const renderFolderTrigger = (entry: { path: string; name: string }, rootEntry?: FolderRoot) => {
    const isOpen = isFolderPopoverOpen('tree', entry.path)
    return (
      <div className={`folder-menu-wrap${isOpen ? ' is-open' : ''}`}>
        <button
          type="button"
          className="folder-more-btn"
          data-tip={t('folderMoreActions', { name: entry.name })}
          aria-label={t('folderMoreActions', { name: entry.name })}
          aria-haspopup="menu"
          aria-expanded={isOpen}
          onClick={(e) => {
            e.stopPropagation()
            const trigger = e.currentTarget
            setSortAnchorEl(null)
            setFilePopover(null)
            setFileContextMenu(null)
            setFolderContextMenu(null)
            setFolderPopover((prev) =>
              prev?.where === 'tree' && prev.entry.path === entry.path
                ? null
                : { entry, where: 'tree', rootEntry, anchorEl: trigger },
            )
          }}
        >
          <MoreHorizontal size={14} strokeWidth={1.75} aria-hidden="true" />
        </button>
      </div>
    )
  }

  const renderNewFolderInput = (depth: number) => (
    <li className="tree-item">
      <div className="tree-row" style={{ paddingLeft: 8 + depth * 14 }}>
        <span className="tree-chevron" aria-hidden="true" />
        <span className="tree-icon" aria-hidden="true">
          <FolderGlyph />
        </span>
        <input
          className="folder-rename-input inline"
          autoFocus
          placeholder={t('untitledFolder')}
          value={newFolderName}
          onChange={(e) => setNewFolderName(e.target.value)}
          onBlur={() => void commitCreateFolder()}
          onKeyDown={(e) => {
            e.stopPropagation()
            if (e.nativeEvent.isComposing) return
            if (e.key === 'Enter') void commitCreateFolder()
            if (e.key === 'Escape') {
              setCreating(null)
              setNewFolderName('')
            }
          }}
        />
      </div>
    </li>
  )

  function renderTreeNode(
    entry: { path: string; name: string; hasSubfolders: boolean },
    depth: number,
  ): ReactElement {
    const rootEntry = roots.find((r) => r.path === entry.path)
    const isRoot = rootEntry !== undefined
    const unavailable = rootEntry !== undefined && !rootEntry.readable
    const readOnly = rootEntry?.readable && !rootEntry.usable
    const isOpen = expanded.has(entry.path) && !unavailable
    const children = treeChildren(listings.get(entry.path), roots)
    const isActive = selectedFolder === entry.path
    const showChevron = !unavailable && (isRoot || entry.hasSubfolders || children.length > 0)
    return (
      <li key={entry.path} className="tree-item">
        <div
          className={`tree-row${isActive ? ' active' : ''}${dropTarget === entry.path ? ' drop-target' : ''}${unavailable ? ' unavailable' : ''}`}
          style={{ paddingLeft: 8 + depth * 14 }}
          role="treeitem"
          aria-selected={isActive}
          aria-expanded={showChevron ? isOpen : undefined}
          tabIndex={0}
          title={isRoot ? entry.path : undefined}
          onClick={() => {
            if (!unavailable) selectFolder(entry.path)
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !unavailable) selectFolder(entry.path)
            if (e.key === 'ArrowRight' && !isOpen) toggleExpanded(entry.path)
            if (e.key === 'ArrowLeft' && isOpen) toggleExpanded(entry.path)
          }}
          onContextMenu={(e) => {
            e.preventDefault()
            setSortAnchorEl(null)
            setFilePopover(null)
            setFileContextMenu(null)
            setFolderPopover(null)
            setFolderContextMenu({
              entry,
              where: 'tree',
              rootEntry,
              x: e.clientX,
              y: e.clientY,
            })
          }}
          draggable={!isRoot}
          onDragStart={(e) => onRowDragStart(e, [entry.path])}
          {...folderDropProps(entry.path, { autoExpand: true })}
        >
          <button
            type="button"
            className="tree-chevron"
            tabIndex={-1}
            aria-hidden="true"
            style={{ visibility: showChevron ? undefined : 'hidden' }}
            onClick={(e) => {
              e.stopPropagation()
              toggleExpanded(entry.path)
            }}
          >
            <ChevronGlyph open={isOpen} />
          </button>
          <span className="tree-icon" aria-hidden="true">
            <FolderGlyph open={isOpen} />
          </span>
          <span className="tree-name">{entry.name}</span>
          {unavailable && <span className="tree-hint">{t('rootUnavailable')}</span>}
          {readOnly && <span className="tree-hint">{tV3Panel(lang, 'folderReadOnly')}</span>}
          {renderFolderTrigger(entry, rootEntry)}
        </div>
        {isOpen && (children.length > 0 || creating?.parent === entry.path) && (
          <ul className="tree-children" role="group">
            {creating?.parent === entry.path && renderNewFolderInput(depth + 1)}
            {children.map((child) => renderTreeNode(child, depth + 1))}
          </ul>
        )}
      </li>
    )
  }

  function renderFolderPanel() {
    const createIn = selectedFolder ?? root?.path
    const canCreate = createIn !== undefined && rootOf(createIn, roots)?.usable === true
    return (
      <div className={`folder-panel${panelDrop ? ' drop-target' : ''}`} {...panelDropProps}>
        <div className="folder-panel-head">
          <span className="folder-panel-title">{t('folders')}</span>
          <div className="folder-panel-actions">
            <button
              type="button"
              className="folder-add-btn folder-add-root-btn"
              data-tip={t('addFolderRoot')}
              aria-label={t('addFolderRoot')}
              onClick={addFolderRoot}
            >
              <FolderPlus size={14} strokeWidth={1.75} aria-hidden="true" />
            </button>
            {canCreate && (
              <button
                type="button"
                className="folder-add-btn folder-new-btn"
                data-tip={t('newFolder')}
                aria-label={t('newFolder')}
                onClick={() => startCreateFolder(createIn)}
              >
                <Plus size={14} strokeWidth={1.75} aria-hidden="true" />
              </button>
            )}
          </div>
        </div>
        {roots.length === 0 ? (
          <div className="folder-empty-state">
            <button type="button" className="folder-empty-cta" onClick={addFolderRoot}>
              <FolderPlus size={15} strokeWidth={1.75} aria-hidden="true" />
              <span>{t('addFolderRoot')}</span>
            </button>
          </div>
        ) : (
          <ul className="tree" role="tree">
            {root && !root.readable ? (
              <li className="folder-unusable">
                <p>{t('rootUnusable')}</p>
                <button
                  type="button"
                  className="as-v2-btn as-v2-btn--sm"
                  onClick={() => void window.aiOffice.pickDefaultSaveDir().then(() => loadRoot())}
                >
                  {t('pickSaveDir')}
                </button>
              </li>
            ) : (
              root && renderTreeNode({ path: root.path, name: root.name, hasSubfolders: true }, 0)
            )}
            {roots
              .slice(1)
              .map((r) =>
                renderTreeNode({ path: r.path, name: r.name, hasSubfolders: r.readable }, 0),
              )}
          </ul>
        )}
      </div>
    )
  }

  const openFileContextMenu = (
    event: ReactMouseEvent,
    entry: RecentEntry,
    context: 'global' | 'folder',
  ) => {
    event.preventDefault()
    setSortAnchorEl(null)
    setFilePopover(null)
    setFolderPopover(null)
    setFolderContextMenu(null)
    setFileContextMenu({ entry, context, x: event.clientX, y: event.clientY })
  }

  function renderFileRow(entry: RecentEntry, context: 'global' | 'folder') {
    const isMenuOpen = filePopover?.entry.path === entry.path && filePopover.context === context
    return (
      <li className="recent-row" key={entry.path}>
        <div
          className={`recent-item${entry.missing ? ' missing' : ''}`}
          title={entry.path}
          role="button"
          tabIndex={0}
          draggable={!entry.missing}
          onDragStart={(e) => onRowDragStart(e, dragPathsFor(entry.path, context))}
          onClick={() => {
            if (entry.missing) setConfirmMissing(entry)
            else void window.aiOffice.openPath(entry.path)
          }}
          onContextMenu={(e) => openFileContextMenu(e, entry, context)}
          onKeyDown={(event) => {
            if (event.key === 'Enter' && event.target === event.currentTarget) {
              if (entry.missing) setConfirmMissing(entry)
              else void window.aiOffice.openPath(entry.path)
            }
          }}
        >
          <span className="col-check" onClick={(event) => event.stopPropagation()}>
            <input
              type="checkbox"
              className="row-check"
              checked={selected.has(entry.path)}
              onChange={(event) => toggleSelect(entry.path, event.target.checked)}
              aria-label={t('selectFile', { name: entry.name })}
            />
          </span>
          <span className="recent-icon" data-module={moduleOfExt(entry.ext)}>
            <FileBadge ext={entry.ext} size={17} />
          </span>
          <span className="recent-name">{entry.name}</span>
          <span className="recent-path" title={dirOf(entry.path)}>
            {(context === 'global' && distinctPaths.get(entry.path)) || locationLabel(entry.path, roots)}
          </span>
          <span className="recent-time">
            {entry.missing ? '—' : formatModified(entry.mtimeMs, i18n)}
          </span>
          <span className="recent-size">{entry.missing ? '—' : formatSize(entry.sizeBytes)}</span>
          <button
            type="button"
            className={`star-btn${entry.starred ? ' starred' : ''}`}
            aria-label={entry.starred ? t('unstar') : t('star')}
            onClick={(event) => {
              event.stopPropagation()
              toggleStar(entry.path)
            }}
          >
            <Star
              size={15}
              strokeWidth={1.75}
              fill={entry.starred ? 'currentColor' : 'none'}
              aria-hidden="true"
            />
          </button>
          <span className="recent-actions" onClick={(event) => event.stopPropagation()}>
            <button
              type="button"
              className="more-btn"
              aria-label={t('moreActions')}
              aria-haspopup="menu"
              aria-expanded={isMenuOpen}
              onClick={(e) => {
                const trigger = e.currentTarget
                setSortAnchorEl(null)
                setFileContextMenu(null)
                setFolderPopover(null)
                setFolderContextMenu(null)
                setFilePopover((prev) =>
                  prev?.entry.path === entry.path && prev.context === context
                    ? null
                    : { entry, context, anchorEl: trigger },
                )
              }}
            >
              <MoreHorizontal size={15} strokeWidth={1.75} aria-hidden="true" />
            </button>
          </span>
        </div>
      </li>
    )
  }

  function renderSubfolderRow(entry: FolderEntry) {
    const isMenuOpen = isFolderPopoverOpen('table', entry.path)
    return (
      <li className="recent-row" key={entry.path}>
        <div
          className={`recent-item folder-item${dropTarget === entry.path ? ' drop-target' : ''}`}
          role="button"
          tabIndex={0}
          draggable
          onDragStart={(e) => onRowDragStart(e, [entry.path])}
          {...folderDropProps(entry.path, { autoExpand: false })}
          onClick={() => {
            expandTo(entry.path)
            selectFolder(entry.path)
          }}
          onKeyDown={(event) => {
            if (event.key === 'Enter' && event.target === event.currentTarget) {
              expandTo(entry.path)
              selectFolder(entry.path)
            }
          }}
          onContextMenu={(e) => {
            e.preventDefault()
            setSortAnchorEl(null)
            setFilePopover(null)
            setFileContextMenu(null)
            setFolderPopover(null)
            setFolderContextMenu({
              entry,
              where: 'table',
              x: e.clientX,
              y: e.clientY,
            })
          }}
        >
          <span className="col-check" aria-hidden="true" />
          <span className="recent-icon folder-badge">
            <FolderGlyph size={22} />
          </span>
          <span className="recent-name">{entry.name}</span>
          <span className="recent-path">{t('folderType')}</span>
          <span className="recent-time">{formatModified(entry.mtimeMs, i18n)}</span>
          <span className="recent-size">—</span>
          <span />
          <span className="recent-actions" onClick={(event) => event.stopPropagation()}>
            <button
              type="button"
              className="more-btn"
              aria-label={t('folderMoreActions', { name: entry.name })}
              aria-haspopup="menu"
              aria-expanded={isMenuOpen}
              onClick={(e) => {
                const trigger = e.currentTarget
                setSortAnchorEl(null)
                setFilePopover(null)
                setFileContextMenu(null)
                setFolderContextMenu(null)
                setFolderPopover((prev) =>
                  prev?.where === 'table' && prev.entry.path === entry.path
                    ? null
                    : { entry, where: 'table', anchorEl: trigger },
                )
              }}
            >
              <MoreHorizontal size={15} strokeWidth={1.75} aria-hidden="true" />
            </button>
          </span>
        </div>
      </li>
    )
  }

  const renderEmpty = (
    hint: string,
    opts?: {
      icon?: StudioEmptyIcon
      actionLabel?: string
      actionIcon?: StudioEmptyIcon
      onAction?: () => void
    },
  ) => (
    <div className="as-v2-empty proj-empty">
      <span className="proj-empty-orb" aria-hidden="true">
        <StudioIconGlyph className="proj-empty-icon" name={opts?.icon ?? 'file-text'} size={22} />
      </span>
      <p className="as-v2-empty-desc empty-hint">{hint}</p>
      {opts?.actionLabel && opts.onAction ? (
        <button type="button" className="studio-empty-cta" onClick={opts.onAction}>
          {opts.actionIcon ? <StudioIconGlyph name={opts.actionIcon} size={15} /> : null}
          <span>{opts.actionLabel}</span>
        </button>
      ) : null}
    </div>
  )

  const clearSearch = () => {
    setSearchQuery('')
    searchInputRef.current?.focus()
  }

  const renderSearchBox = () => (
    <div className={`file-search${searchActive ? ' active' : ''}`}>
      <Search size={15} strokeWidth={1.75} aria-hidden="true" />
      <input
        ref={searchInputRef}
        type="search"
        value={searchQuery}
        placeholder={t('searchFilesPlaceholder')}
        aria-label={t('searchFilesPlaceholder')}
        spellCheck={false}
        onChange={(e) => setSearchQuery(e.target.value)}
        onBlur={() => setSearchRequested(false)}
        onCompositionStart={() => {
          composingRef.current = true
        }}
        onCompositionEnd={(e) => {
          composingRef.current = false
          setSearchQuery(e.currentTarget.value)
        }}
        onKeyDown={(e) => {
          if (e.nativeEvent.isComposing) return
          if (e.key === 'Escape' && (searchQuery || searchRequested)) {
            e.stopPropagation()
            e.preventDefault()
            setSearchRequested(false)
            clearSearch()
          }
        }}
      />
      {searchQuery && (
        <button
          type="button"
          className="file-search-clear"
          aria-label={t('searchClear')}
          onClick={clearSearch}
        >
          <X size={12} strokeWidth={1.75} aria-hidden="true" />
        </button>
      )}
    </div>
  )

  const renderSearchRow = (hit: FileSearchHit) => (
    <li
      key={hit.path}
      className="search-row"
      role="button"
      tabIndex={0}
      onClick={() => void window.aiOffice.openPath(hit.path)}
      onKeyDown={(e) => {
        if (e.key === 'Enter') void window.aiOffice.openPath(hit.path)
      }}
    >
      <span className="recent-icon" data-module={moduleOfExt(hit.ext)}>
        <FileBadge ext={hit.ext} size={17} />
      </span>
      <div className="search-main">
        <div className="search-head">
          <span className="search-name">{highlightText(hit.name, hit.needles)}</span>
          <span className="search-path" title={dirOf(hit.path)}>
            {highlightText(locationLabel(hit.path, roots), hit.needles)}
          </span>
        </div>
        {hit.snippet && (
          <p className="search-snippet">
            {hit.snippet.map((part, i) =>
              part.hit ? (
                <mark key={i} className="search-hit">
                  {part.text}
                </mark>
              ) : (
                <span key={i}>{part.text}</span>
              ),
            )}
          </p>
        )}
      </div>
      <span className="search-time">{formatModified(hit.mtimeMs, i18n)}</span>
    </li>
  )

  const renderSearchResults = () => {
    const page = searchPage
    const busy = !!page && (page.index.pending > 0 || page.index.scanning)
    return (
      <div className="search-results" aria-live="polite">
        {busy && (
          <div className="search-status">
            <span className="load-more-spinner" />
            {t('searchIndexing', { n: page.index.pending })}
          </div>
        )}
        {page && page.hits.length === 0 && !busy
          ? renderEmpty(t('searchNoResults', { q }), {
              icon: 'search',
              actionLabel: t('searchClear'),
              actionIcon: 'close',
              onAction: clearSearch,
            })
          : page && <ul className="search-list">{page.hits.map(renderSearchRow)}</ul>}
      </div>
    )
  }

  const renderSearchHeading = () => {
    const total = searchPage?.total ?? 0
    return (
      <div className="recents-heading">
        <span className="file-count">
          {t(total === 1 ? 'searchResultCountOne' : 'searchResultCount', { n: total })}
        </span>
      </div>
    )
  }

  function renderFolderContent() {
    if (roots.length === 0) return null
    const total = folderSubfolders.length + folderFiles.length
    const sortedFiles = fileSort === 'oldest' ? [...folderFiles].reverse() : folderFiles
    const activeRoot = selectedFolder ? rootOf(selectedFolder, roots) : null
    const crumbs = activeRoot && selectedFolder ? crumbsOf(activeRoot, selectedFolder) : []
    const folderWorkspace = selectedFolder ? owningWorkspace(selectedFolder, agentScope.workspaces) ?? null : null
    const isAgentFolder = !!folderWorkspace && agentScope.current?.id === folderWorkspace.id
    const folderTitle = crumbs[crumbs.length - 1]?.name ?? activeRoot?.name ?? ''
    const writable = activeRoot?.usable === true
    return (
      <main className="content studio-stage studio-folder-view">
        <section className="studio-folder-stage" aria-label={t('folders')}>
          <div className="studio-folder-head">
            <div className="studio-folder-identity">
              <button
                type="button"
                className="studio-icon-btn studio-folder-back"
                aria-label={tHome(lang, 'backHome')}
                data-tip={tHome(lang, 'backHome')}
                data-testid="home-back"
                onClick={goHome}
              >
                <ChevronRight size={16} strokeWidth={1.75} aria-hidden="true" />
              </button>
              <span className="studio-folder-glyph" aria-hidden="true">
                <FolderOpen size={20} strokeWidth={1.6} />
              </span>
              <div className="studio-folder-text">
                <h1 className="studio-folder-title">
                  {folderTitle}
                </h1>
                <div className="studio-folder-sub">
                  {crumbs.length > 1 ? (
                    <nav className="studio-breadcrumbs" aria-label={t('folders')}>
                      {crumbs.map((c, idx) => (
                        <span key={c.path} className="studio-crumb-wrap">
                          {idx > 0 && <ChevronRight size={12} strokeWidth={1.75} aria-hidden="true" />}
                          <button
                            type="button"
                            className={`studio-crumb${idx === crumbs.length - 1 ? ' is-current' : ''}`}
                            aria-current={idx === crumbs.length - 1 ? 'location' : undefined}
                            onClick={() => selectFolder(c.path)}
                          >
                            {c.name}
                          </button>
                        </span>
                      ))}
                    </nav>
                  ) : (
                    activeRoot && <span className="studio-folder-path" title={activeRoot.path}>{shortParent(activeRoot.path)}</span>
                  )}
                  <span className={`studio-folder-state${writable ? ' is-writable' : ''}`}>
                    {tHome(lang, writable ? 'folderWritable' : 'folderReadOnly')}
                  </span>
                </div>
              </div>
              {activeRoot && <button type="button" className="studio-pill-toggle studio-folder-export" onClick={() => setContinuity({
                mode: 'export',
                root: activeRoot.path,
                paths: folderSelectedPaths.map(path => path.slice(activeRoot.path.replace(/[\\/]+$/, '').length + 1).replaceAll('\\', '/')),
              })}>
                <Upload size={14} strokeWidth={1.75} aria-hidden="true" />
                {continuationLabels(lang).export}
              </button>}
            </div>
            {isAgentFolder ? (
              // With the Agent panel open, the panel is the composer; never show two inputs side by side.
              <div className={`studio-folder-compose${companionOpen ? ' is-collapsed' : ''}`} inert={companionOpen || undefined}>
                <div className="studio-folder-compose-inner">
                  <StudioComposer
                    lang={lang}
                    scope={agentScope}
                    starredCount={navCounts.starred}
                    disabled={!window.agentRuntime}
                    scopeMenuOpen={scopeMenuAnchor !== null}
                    onSubmit={submitHomePrompt}
                    onPasteFiles={pasteFolderFiles}
                    onScopeClick={(anchor) => setScopeMenuAnchor(anchor)}
                  />
                </div>
              </div>
            ) : agentScope.current && pendingWorkspaceId === null ? (
              <div className="studio-folder-notice" role="status">
                <Sparkles size={14} strokeWidth={1.75} aria-hidden="true" />
                <span className="studio-folder-notice-text">
                  {tHome(lang, 'agentElsewhere', { name: clipName(agentScope.current.title, 24) })}
                </span>
                <button
                  type="button"
                  className="studio-folder-notice-action"
                  onClick={() => agentScope.current && void enterWorkspace(agentScope.current)}
                >
                  {tHome(lang, 'backToWorkspace', { name: clipName(agentScope.current.title, 14) })}
                </button>
              </div>
            ) : null}
            {renderFolderCreates()}
          </div>
        </section>

        <section className="recents studio-library-card" aria-label={t('folders')}>
          <div className="recents-toolbar">
            {folderSelectedPaths.length > 0 ? (
              <div className="selection-bar">
                <span className="selection-count">
                  {t('selectedCount', { n: folderSelectedPaths.length })}
                </span>
                {activeRoot && <button type="button" className="selection-action" onClick={() => setDelivery({
                  root: activeRoot.path, paths: folderSelectedPaths.map(path => path.slice(activeRoot.path.replace(/[\\/]+$/, '').length + 1).replaceAll('\\', '/')),
                })}>{tV3Panel(lang, 'deliveryPrepare')}</button>}
                {activeRoot && folderSelectedPaths.every(path => /\.(?:md|markdown)$/i.test(path)) &&
                  <button type="button" className="selection-action" onClick={() => setMarkdownOrganizer({
                    root: activeRoot.path, paths: folderSelectedPaths.map(path => path.slice(activeRoot.path.replace(/[\\/]+$/, '').length + 1).replaceAll('\\', '/')),
                  })}>{markdownOrganizerLabels(lang)[folderSelectedPaths.length === 1 ? 'split' : 'merge']}</button>}
                {selectedFolder && editableAt(selectedFolder) && (
                  <>
                    <button
                      type="button"
                      className="selection-action"
                      onClick={() => startMove(folderSelectedPaths)}
                    >
                      {t('moveToFolder')}
                    </button>
                    <button
                      type="button"
                      className="selection-action danger"
                      onClick={() => deleteFiles(folderSelectedPaths)}
                    >
                      {t('deleteFiles')}
                    </button>
                  </>
                )}
                <button
                  type="button"
                  className="selection-action"
                  onClick={() => setSelected(new Set())}
                >
                  {t('cancel')}
                </button>
              </div>
            ) : (
              <FilterPills label={t('filterAria')} activeKey={filter} layoutKey={lang}>
                {FILTERS.map((f) => (
                  <button
                    type="button"
                    role="tab"
                    aria-selected={filter === f.key}
                    key={f.key}
                    className={`filter-pill${filter === f.key ? ' active' : ''}`}
                    onClick={() => changeFilter(f.key)}
                  >
                    {t(f.label)}
                  </button>
                ))}
              </FilterPills>
            )}
            <div className="file-search-group">{renderSearchBox()}</div>
            {searchActive ? (
              renderSearchHeading()
            ) : (
              <div className="recents-heading folder-heading">
                <span className="file-count">
                  {t(total === 1 ? 'itemCountOne' : 'itemCount', { n: total })}
                </span>
              </div>
            )}
          </div>

          {searchActive ? (
            renderSearchResults()
          ) : total === 0 ? (
            renderEmpty(filter === 'all' ? t('emptyFolder') : t('emptyFiltered'), {
              icon: filter === 'all' ? 'folder-open' : 'file-text',
              actionLabel: filter !== 'all' ? t('filterAll') : undefined,
              onAction: filter !== 'all' ? () => changeFilter('all') : undefined,
            })
          ) : (
            <div
              className={`recent-table${folderSelectedPaths.length > 0 ? ' has-selection' : ''}`}
            >
              <div className="recent-columns">
                <span className="col-check">
                  <input
                    type="checkbox"
                    checked={folderAllSelected}
                    disabled={folderFiles.length === 0}
                    onChange={toggleSelectAllFolder}
                    aria-label={t('selectAll')}
                  />
                </span>
                <span className="col-name">{t('colName')}</span>
                <span className="col-path">{t('colLocation')}</span>
                {renderModifiedHeader()}
                <span className="col-size">{t('colSize')}</span>
                <span />
                <span />
              </div>
              <ul className="recent-list">
                {folderSubfolders.map((entry) => renderSubfolderRow(entry))}
                {sortedFiles.map((entry) => renderFileRow(entry, 'folder'))}
              </ul>
            </div>
          )}
        </section>
      </main>
    )
  }

  function renderGlobalContent() {
    const empty = !navCounts.recent && !navCounts.starred && !entries.length &&
      !searchActive && !searchRequested && filter === 'all' && !groupFilter && tab === 'home'
    const filterItems: MenuEntry[] = FILTERS.map(f => ({
      id: f.key, label: t(f.label), checked: filter === f.key, onSelect: () => changeFilter(f.key),
    }))
    const filterLabel = t(FILTERS.find(f => f.key === filter)!.label)
    if (view === 'starred' && !searchActive && starredGroups.length) {
      filterItems.push(
        { type: 'separator', id: 'group-separator' },
        { type: 'header', id: 'groups', label: t('groupFilterAria') },
        ...[null, ...starredGroups].map((group, index) => ({
          id: 'group-' + index, label: group ?? t('filterAll'), checked: group === groupFilter,
          onSelect: () => changeGroupFilter(group),
        })),
      )
    }
    return (
      <main className={'content studio-stage studio-home' + (empty ? ' is-fresh' : '')} data-view={tab}>
        <HomeLauncher
          launchRef={launchRef}
          view={tab}
          workspace={workspaceMenuProps}
          items={NEW_ITEMS}
          onAgent={openAgent}
        />

        {!empty && (
          <section
            className={`recents studio-library${entries.length === 0 && !searchActive ? ' is-empty' : ''}`}
            aria-label={view === 'recent' ? t('secRecent') : t('secStarred')}
          >
            <div className="recents-toolbar">
              {selectedPaths.length > 0 ? (
                <div className="selection-bar">
                  <span className="selection-count">
                    {t('selectedCount', { n: selectedPaths.length })}
                  </span>
                  {canMove && (
                    <button
                      type="button"
                      className="selection-action"
                      onClick={() => startMove(selectedPaths)}
                    >
                      {t('moveToFolder')}
                    </button>
                  )}
                  {view === 'starred' ? (
                    <button
                      type="button"
                      className="selection-action"
                      onClick={() => unstarSelected(selectedPaths)}
                    >
                      {t('unstar')}
                    </button>
                  ) : (
                    <button
                      type="button"
                      className="selection-action"
                      onClick={() => removeRecent(selectedPaths)}
                    >
                      {t('removeFromList')}
                    </button>
                  )}
                  <button
                    type="button"
                    className="selection-action danger"
                    onClick={() => deleteFiles(selectedPaths)}
                  >
                    {t('deleteFiles')}
                  </button>
                  <button
                    type="button"
                    className="selection-action"
                    onClick={() => setSelected(new Set())}
                  >
                    {t('cancel')}
                  </button>
                </div>
              ) : (
                <HomeMenuButton className={'studio-command studio-filter' + (filter !== 'all' || groupFilter ? ' is-active' : '')}
                  testId="home-filter" label={t('filterAria')} items={filterItems}>
                  <ListFilter size={17} strokeWidth={1.75} aria-hidden="true" />
                  {filter !== 'all' && <span>{filterLabel}</span>}
                  {!searchActive && groupFilter && <span>{groupFilter}</span>}
                </HomeMenuButton>
              )}
              <div className="file-search-group">{renderSearchBox()}</div>
              {searchActive ? (
                renderSearchHeading()
              ) : (
                <div className="recents-heading">
                  {tab === 'home' && t('secRecent')}
                  <span className="file-count">{t(listTotal === 1 ? 'fileCountOne' : 'fileCount', { n: listTotal })}</span>
                </div>
              )}
            </div>

            {searchActive ? (
              renderSearchResults()
            ) : entries.length === 0 ? (
              renderEmpty(
                view === 'starred'
                  ? t('emptyStarred')
                  : navCounts.recent === 0 && filter === 'all'
                    ? t('emptyRecent')
                    : t('emptyFiltered'),
                view === 'starred'
                  ? {
                      icon: 'star',
                      actionLabel: filter !== 'all' ? t('filterAll') : t('navRecent'),
                      actionIcon: filter !== 'all' ? undefined : 'clock',
                      onAction:
                        filter !== 'all' ? () => changeFilter('all') : () => changeView('recent'),
                    }
                  : filter !== 'all'
                    ? {
                        icon: 'file-text',
                        actionLabel: t('filterAll'),
                        onAction: () => changeFilter('all'),
                      }
                    : { icon: 'folder-open' },
              )
            ) : (
              <div className={`recent-table${selectedPaths.length > 0 ? ' has-selection' : ''}`}>
                <div className="recent-columns">
                  <span className="col-check">
                    <input
                      type="checkbox"
                      checked={allSelected}
                      onChange={toggleSelectAll}
                      aria-label={t('selectAll')}
                    />
                  </span>
                  <span className="col-name">{t('colName')}</span>
                  <span className="col-path">{t('colLocation')}</span>
                  {renderModifiedHeader()}
                  <span className="col-size">{t('colSize')}</span>
                  <span />
                  <span />
                </div>
                <ul className="recent-list">
                  {(fileSort === 'oldest' ? [...entries].reverse() : entries).map((entry) =>
                    renderFileRow(entry, 'global'),
                  )}
                </ul>
                {hasMore && (
                  <div ref={sentinelRef} className="load-more" aria-hidden="true">
                    <span className="load-more-spinner" />
                  </div>
                )}
              </div>
            )}
          </section>
        )}
      </main>
    )
  }

  const movingDirs = (paths: string[]) =>
    paths.filter((p) => {
      if (listings.has(p)) return true
      const parent = listings.get(dirOf(p))
      return parent?.folders.some((f) => f.path === p) ?? false
    })


  const onSidebarResizeStart = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return
    const startX = e.clientX
    const startW = folderDockRef.current?.getBoundingClientRect().width ?? 248
    const sign = getComputedStyle(e.currentTarget).direction === 'rtl' ? -1 : 1
    const el = e.currentTarget
    el.setPointerCapture(e.pointerId)
    setSidebarResizing(true)
    let next = startW
    const move = (ev: PointerEvent) => {
      next = Math.min(
        SIDEBAR_MAX_WIDTH,
        Math.max(SIDEBAR_MIN_WIDTH, startW + sign * (ev.clientX - startX)),
      )
      folderDockRef.current?.style.setProperty('--studio-folder-w', next + 'px')
    }
    const finish = () => {
      el.removeEventListener('pointermove', move)
      el.removeEventListener('pointerup', finish)
      el.removeEventListener('pointercancel', finish)
      el.removeEventListener('lostpointercapture', finish)
      setSidebarWidth(next)
      setSidebarResizing(false)
      try {
        localStorage.setItem(SIDEBAR_WIDTH_KEY, String(Math.round(next)))
      } catch {

      }
    }
    el.addEventListener('pointermove', move)
    el.addEventListener('pointerup', finish)
    el.addEventListener('pointercancel', finish)
    el.addEventListener('lostpointercapture', finish)
  }

  const onCompanionResizeStart = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return
    const startX = e.clientX
    const startW = companionDockRef.current?.getBoundingClientRect().width ?? 388
    const sign = getComputedStyle(e.currentTarget).direction === 'rtl' ? 1 : -1
    const el = e.currentTarget
    el.setPointerCapture(e.pointerId)
    setCompanionResizing(true)
    let next = startW
    const move = (ev: PointerEvent) => {
      const maxW = Math.max(
        COMPANION_MIN_WIDTH,
        Math.min(COMPANION_MAX_WIDTH, Math.round(window.innerWidth * 0.6)),
      )
      next = Math.min(maxW, Math.max(COMPANION_MIN_WIDTH, startW + sign * (ev.clientX - startX)))
      companionDockRef.current?.style.setProperty('--studio-agent-w', next + 'px')
    }
    const finish = () => {
      el.removeEventListener('pointermove', move)
      el.removeEventListener('pointerup', finish)
      el.removeEventListener('pointercancel', finish)
      el.removeEventListener('lostpointercapture', finish)
      setCompanionWidth(next)
      setCompanionResizing(false)
      try {
        localStorage.setItem(COMPANION_WIDTH_KEY, String(Math.round(next)))
      } catch {

      }
    }
    el.addEventListener('pointermove', move)
    el.addEventListener('pointerup', finish)
    el.addEventListener('pointercancel', finish)
    el.addEventListener('lostpointercapture', finish)
  }

  const sortMenuItems: MenuEntry[] = [
    {
      id: 'recent',
      label: t('sortRecent'),
      checked: fileSort === 'recent',
      onSelect: () => setFileSort('recent'),
    },
    {
      id: 'oldest',
      label: t('sortOldest'),
      checked: fileSort === 'oldest',
      onSelect: () => setFileSort('oldest'),
    },
  ]

  return (
    <div className="home">

      <header className={'studio-topbar' + (selectedFolder ? '' : ' is-launcher')}>
        <div className="studio-topbar-leading">
          <button
            type="button"
            className={`studio-icon-btn studio-tree-toggle${folderDrawerOpen ? ' is-active' : ''}`}
            aria-expanded={folderDrawerOpen}
            aria-label={t('folders')}
            data-tip={tHome(lang, 'toggleTree')}
            data-testid="home-tree-toggle"
            onClick={() => setDock('tree', !folderDrawerOpen)}
          >
            <FolderTree size={16} strokeWidth={1.75} aria-hidden="true" />
          </button>

          <button type="button" className="studio-brand" aria-label={tHome(lang, 'backHome')}
            disabled={!selectedFolder && tab === 'home'} onClick={goHome}>
            <img className="logo-lockup" src={appIcon} alt="" />
            <span className="logo-name">NeuProse</span>
          </button>
        </div>
        {!selectedFolder && (
          <LibraryTabs
            view={tab}
            labels={{ home: tHome(lang, 'homeTab'), recent: t('secRecent'), starred: t('secStarred') }}
            onChange={changeView}
          />
        )}
        {(selectedFolder || agentScope.current) && (
          <WorkspaceSwitcher {...workspaceMenuProps} pending={pendingWorkspaceId !== null} />
        )}
        <div className="studio-topbar-actions">
          <UpdatePill lang={lang} updater={appUpdater} onOpen={updatePrompt.show} />
          <button
            type="button"
            className={`studio-agent-toggle${companionOpen ? ' is-active' : ''}`}
            aria-expanded={companionOpen}
            aria-label="Agent"
            data-testid="home-agent-toggle"
            data-tour="agent"
            ref={agentToggle}
            onClick={event => companionOpen ? closeAgent() : openAgent(event.currentTarget)}
          >
            <Sparkles size={15} strokeWidth={1.75} aria-hidden="true" />
            <span>Agent</span>
          </button>

          <SettingsTriggerButton
            open={settingsOpen}
            onClick={() => openSettings(null)}
          />
        </div>
      </header>


      <div className="studio-workspace">
        <div
          ref={folderDockRef}
          className={`studio-folder-dock${folderDrawerOpen ? '' : ' collapsed'}${sidebarResizing ? ' is-resizing' : ''}`}
          style={
            sidebarWidth === null
              ? undefined
              : ({ '--studio-folder-w': `${sidebarWidth}px` } as CSSProperties)
          }
          aria-hidden={!folderDrawerOpen}
          inert={!folderDrawerOpen ? true : undefined}
        >
          <aside className="sidebar studio-folder-card" ref={sidebarRef}>
            {renderFolderPanel()}
          </aside>
        </div>
        {folderDrawerOpen && (
          <div
            className="sidebar-resizer"
            role="separator"
            aria-orientation="vertical"
            aria-label={t('folders')}
            onPointerDown={onSidebarResizeStart}
          />
        )}

        {selectedFolder && rootOf(selectedFolder, roots)?.readable ? (
          renderFolderContent()
        ) : (
          renderGlobalContent()
        )}

        {companionOpen && (
          <div
            className="sidebar-resizer companion-resizer"
            role="separator"
            aria-orientation="vertical"
            aria-label={t('navAsk')}
            aria-valuemin={COMPANION_MIN_WIDTH}
            aria-valuemax={COMPANION_MAX_WIDTH}
            aria-valuenow={Math.round(companionWidth ?? 388)}
            tabIndex={0}
            title={tHome(lang, 'resizeAgent')}
            onPointerDown={onCompanionResizeStart}
            onKeyDown={(e) => {
              const cur = companionWidth ?? 388
              const maxW = Math.max(
                COMPANION_MIN_WIDTH,
                Math.min(COMPANION_MAX_WIDTH, Math.round(window.innerWidth * 0.6)),
              )
              let next: number | null = null
              if (e.key === 'ArrowLeft') next = Math.min(maxW, cur + 24)
              else if (e.key === 'ArrowRight') next = Math.max(COMPANION_MIN_WIDTH, cur - 24)
              else if (e.key === 'Home') next = COMPANION_MIN_WIDTH
              else if (e.key === 'End') next = maxW
              if (next === null) return
              e.preventDefault()
              setCompanionWidth(next)
              try {
                localStorage.setItem(COMPANION_WIDTH_KEY, String(Math.round(next)))
              } catch {

              }
            }}
            onDoubleClick={() => {
              setCompanionWidth(null)
              try {
                localStorage.removeItem(COMPANION_WIDTH_KEY)
              } catch {

              }
            }}
          />
        )}

        <div
            ref={companionDockRef}
            onKeyDown={event => {
              if (event.key !== 'Escape' || event.defaultPrevented || event.nativeEvent.isComposing) return
              if (!(event.target instanceof HTMLTextAreaElement)) return
              if (event.currentTarget.querySelector('[role="dialog"], [role="listbox"], [role="menu"]')) return
              event.preventDefault()
              closeAgent()
            }}
            className={`home-agent-companion-dock${companionOpen ? '' : ' collapsed'}${companionResizing ? ' is-resizing' : ''}`}
            style={
              companionWidth === null
                ? undefined
                : ({ '--studio-agent-w': `${companionWidth}px` } as CSSProperties)
            }
            aria-hidden={!companionOpen}
            inert={!companionOpen ? true : undefined}
          >
            <aside className="home-agent-companion" aria-label={t('navAsk')}>
              <KbAskPanel
                onCollapse={closeAgent}
                handoff={handoff}
                onDraftTarget={target => { panelDraftTarget.current = target }}
                onOpenPath={(path) => void window.aiOffice.openPath(path)}
                onOpenModelSettings={() => openSettings({ section: 'aiModel' })}
              />
            </aside>
          </div>
      </div>


      <MenuPopover
        open={scopeMenuAnchor !== null}
        anchorEl={scopeMenuAnchor}
        align="start"
        ariaLabel={tHome(lang, 'switcherAria')}
        className="studio-ws-menu"
        items={workspaceMenuItems(workspaceMenuProps)}
        onClose={() => setScopeMenuAnchor(null)}
      />

      <MenuPopover
        open={sortAnchorEl !== null}
        anchorEl={sortAnchorEl}
        align="start"
        ariaLabel={t('colModified')}
        items={sortMenuItems}
        onClose={() => setSortAnchorEl(null)}
      />

      <MenuPopover
        open={filePopover !== null}
        anchorEl={filePopover?.anchorEl ?? null}
        align="end"
        ariaLabel={t('moreActions')}
        items={filePopover ? buildFileMenuItems(filePopover.entry, filePopover.context) : []}
        onClose={() => setFilePopover(null)}
      />

      {fileContextMenu ? (
        <ContextMenu
          x={fileContextMenu.x}
          y={fileContextMenu.y}
          ariaLabel={t('moreActions')}
          items={buildFileMenuItems(fileContextMenu.entry, fileContextMenu.context)}
          onClose={() => setFileContextMenu(null)}
        />
      ) : null}

      <MenuPopover
        open={folderPopover !== null}
        anchorEl={folderPopover?.anchorEl ?? null}
        align="end"
        ariaLabel={
          folderPopover ? t('folderMoreActions', { name: folderPopover.entry.name }) : undefined
        }
        items={
          folderPopover
            ? buildFolderMenuItems(
                folderPopover.entry,
                folderPopover.where,
                folderPopover.rootEntry,
              )
            : []
        }
        onClose={() => setFolderPopover(null)}
      />

      {folderContextMenu ? (
        <ContextMenu
          x={folderContextMenu.x}
          y={folderContextMenu.y}
          ariaLabel={t('folderMoreActions', { name: folderContextMenu.entry.name })}
          items={buildFolderMenuItems(
            folderContextMenu.entry,
            folderContextMenu.where,
            folderContextMenu.rootEntry,
          )}
          onClose={() => setFolderContextMenu(null)}
        />
      ) : null}


      {delivery && <ProjectDeliveryDialog root={delivery.root} paths={delivery.paths} onClose={() => setDelivery(null)} />}
      {formatCopy && <FormatCopyDialog {...formatCopy} onClose={() => setFormatCopy(null)} />}
      {continuity && <ProjectContinuityDialog request={continuity} onClose={() => setContinuity(null)} onOpen={openContinuedProject} />}
      {markdownOrganizer && <MarkdownOrganizerDialog {...markdownOrganizer} onClose={() => setMarkdownOrganizer(null)} />}
      {renameTarget && (
        <RenameDialog
          target={renameTarget}
          onCancel={() => setRenameTarget(null)}
          onSubmit={(nextBase) => void submitRenameDialog(nextBase)}
        />
      )}

      {confirmDelete && (
        <ConfirmDialog
          danger
          title={t('deleteModalTitle')}
          description={
            confirmDelete.length === 1
              ? t('deleteConfirmOne', { name: fileName(confirmDelete[0]) })
              : t('deleteConfirmMany', { n: confirmDelete.length })
          }
          cancelLabel={t('cancel')}
          confirmLabel={t('delete')}
          onCancel={() => setConfirmDelete(null)}
          onConfirm={confirmDeleteNow}
        >
          {confirmDelete.length > 1 ? (
            <ul className="modal-file-list">
              {confirmDelete.slice(0, 6).map((p) => (
                <li key={p}>{fileName(p)}</li>
              ))}
              {confirmDelete.length > 6 && (
                <li>{t('deleteMoreCount', { n: confirmDelete.length })}</li>
              )}
            </ul>
          ) : null}
        </ConfirmDialog>
      )}

      {confirmDeleteFolder && (
        <ConfirmDialog
          danger
          title={t('deleteFolderTitle')}
          description={t('deleteFolderConfirm', { name: fileName(confirmDeleteFolder) })}
          cancelLabel={t('cancel')}
          confirmLabel={t('delete')}
          onCancel={() => setConfirmDeleteFolder(null)}
          onConfirm={() => void confirmDeleteFolderNow()}
        />
      )}

      {confirmMissing && (
        <ConfirmDialog
          danger
          title={t('missingFileTitle')}
          description={t('missingFileBody', { name: confirmMissing.name })}
          cancelLabel={t('cancel')}
          confirmLabel={t('removeFromList')}
          onCancel={() => setConfirmMissing(null)}
          onConfirm={() => {
            removeRecent([confirmMissing.path])
            setConfirmMissing(null)
          }}
        />
      )}

      {movePicker && canMove && (
        <FolderPicker
          roots={roots}
          currentDirs={new Set(movePicker.map(dirOf))}
          movingDirs={movingDirs(movePicker)}
          count={movePicker.length}
          onCancel={() => setMovePicker(null)}
          onPick={(dir) => void doMove(movePicker, dir, 'ask')}
          onError={(msg) => setErrorAlert(msg)}
        />
      )}

      {groupPicker && (
        <GroupPicker
          groups={starredGroups}
          count={groupPicker.length}
          onCancel={() => setGroupPicker(null)}
          onPick={(group) => assignGroup(groupPicker, group)}
          onCreate={(name) => assignGroup(groupPicker, name)}
          onRemove={() => assignGroup(groupPicker, null)}
        />
      )}

      {conflict && (
        <ConflictPrompt
          names={conflict.paths.map(fileName)}
          onChoose={(policy) => {
            if (policy === 'skip') setConflict(null)
            else void doMove(conflict.paths, conflict.targetDir, policy)
          }}
        />
      )}

      {errorAlert && (
        <ModalDialog
          role="alertdialog"
          size="sm"
          title={t('renameFailed')}
          description={errorAlert}
          onClose={() => setErrorAlert(null)}
          footer={
            <button
              type="button"
              className="as-v2-btn is-primary"
              onClick={() => setErrorAlert(null)}
            >
              {t('intgConfirm')}
            </button>
          }
        />
      )}


      {settingsOpen && (
        <SettingsModal
          onClose={() => setSettingsOpen(false)}
          target={settingsTarget}
          onReplayTour={() => {
            setSettingsOpen(false)
            setTourOpen(true)
          }}
        />
      )}

      {tourOpen && <OnboardingTour onClose={closeTour} />}

      {updatePrompt.open && <UpdateDialog lang={lang} updater={appUpdater} onClose={updatePrompt.hide} />}

      <DropToOpenOverlay />
    </div>
  )
}
