import { useRef, useState, type ReactNode, type Ref } from 'react'
import { AlignCenter, AlignLeft, AlignRight, Bold, Highlighter, Italic, List, ListOrdered, Quote, SeparatorHorizontal, Sigma, SquareSigma, Strikethrough, Subscript, Superscript, Underline } from 'lucide-react'
import { AdaptiveRibbonBody, Dropdown, RIBBON_TOGGLE_SHORTCUT, RibbonTabsOverflow, useAdaptiveRibbonTabs, useRibbonCollapse, V2Icon } from '@neuprose/ui'
import type { Lang } from '@neuprose/i18n'
import type { LatexFileEntry } from '../../shared/ipc'
import { formatActionLabel, formatLabel } from '../format-strings'
import type { LatexFormatAction } from '../language/latex-format'
import type { LxStrings } from '../workbench-strings'
import type { SidebarPanel } from './LeftSidebar'

export type DocumentView = 'source' | 'split' | 'pdf'
export type InsertAction = 'symbols' | 'table' | 'figure' | 'bib' | 'template'
type Icon = Parameters<typeof V2Icon>[0]['name']
type Tab = 'format' | 'insert' | 'view'
interface Props {
  s: LxStrings; lang: Lang; inert: boolean; canSave: boolean; canUndo: boolean; canRedo: boolean; canEdit: boolean
  canInsert: boolean; canFormat: boolean; dirty: boolean; canCompile: boolean; compiling: boolean; canSync: boolean; syncTip: string
  canManage: boolean; canExport: boolean; canOpen: boolean; canSetup: boolean; setupTitle?: string; setupRef: Ref<HTMLButtonElement>
  activeFormats: ReadonlySet<LatexFormatAction>; onFormat: (action: LatexFormatAction) => void
  autoCompile: boolean; autoCompileDisabled: boolean; roots: LatexFileEntry[]; rootId: string; onRoot: (id: string) => void
  view: DocumentView; splitDisabled: boolean; sidebarPanel: SidebarPanel | null; agentOpen: boolean; drawerOpen: boolean
  wrap: boolean; math: boolean; fontSize: number; onFontSize: (size: number) => void
  onView: (view: DocumentView) => void; onSidebar: (panel: SidebarPanel) => void; onInsert: (action: InsertAction) => void
  onSave: () => void; onSaveAll: () => void; onUndo: () => void; onRedo: () => void; onOpen: () => void
  onImportZip: () => void; onExportZip: () => void; onFind: () => void; onReplace: () => void; onComment: () => void
  onCompile: () => void; onCancel: () => void; onSync: () => void; onSetup: () => void; onAutoCompile: () => void
  onAgent: () => void; onDrawer: () => void; onWrap: () => void; onMath: () => void
}

export function LatexRibbon(p: Props) {
  const { s, lang } = p
  const [tab, setTab] = useState<Tab>('format')
  const barRef = useRef<HTMLDivElement>(null)
  const hiddenTabs = useAdaptiveRibbonTabs(barRef, tab)
  const moreLabel = lang.startsWith('zh') ? '更多' : 'More'
  const ribbon = useRibbonCollapse('latex.ribbonCollapsed', { collapse: s.collapseRibbon, expand: s.expandRibbon })
  const tabs: [Tab, string][] = [['format', formatLabel(lang, 'format')], ['insert', s.insert], ['view', s.view]]
  const group = (label: string, content: ReactNode, icon: Icon, priority?: 'high') => <div className="ribbon-group" data-ribbon-group=""
    role="group" aria-label={label} data-ribbon-label={label} data-ribbon-icon={icon} data-ribbon-priority={priority}>
    <div className="ribbon-group-items">{content}</div><span className="ribbon-group-label">{label}</span>
  </div>
  const button = (label: string, icon: Icon, handler: () => void, options: {
    id?: string; disabled?: boolean; pressed?: boolean; quick?: boolean; iconOnly?: boolean; tip?: string; preserveFocus?: boolean; className?: string
  } = {}) => <button type="button" className={`${options.quick ? 'qa-btn' : 'rb-btn'}${options.pressed ? ' active' : ''} ${options.className ?? ''}`}
    data-testid={options.id} data-tip={options.tip ?? label} aria-label={label} aria-pressed={options.pressed}
    disabled={options.disabled} onClick={handler} onMouseDown={options.preserveFocus ? (event) => event.preventDefault() : undefined}>
    <V2Icon name={icon} size={16} />{!options.iconOnly && <span>{label}</span>}
  </button>
  const formatButton = (action: LatexFormatAction, Symbol: typeof Bold) => <button type="button" className="rb-btn latex-format-button"
    data-tip={formatActionLabel(lang, action)} aria-label={formatActionLabel(lang, action)} aria-pressed={p.activeFormats.has(action)}
    data-testid={`latex-format-${action}`} disabled={!p.canFormat} onMouseDown={(event) => event.preventDefault()} onClick={() => p.onFormat(action)}><Symbol size={16} /></button>
  const menu = (label: string, items: LatexFormatAction[], empty: LatexFormatAction | '' = '') => <Dropdown<LatexFormatAction | ''>
    className="latex-format-dropdown" value={items.find((action) => p.activeFormats.has(action)) ?? empty} ariaLabel={label} disabled={!p.canFormat}
    options={[...(empty === '' ? [{ value: '' as const, label, disabled: true }] : []), ...items.map((action) => ({ value: action, label: formatActionLabel(lang, action) }))]}
    onPick={(action) => { if (action) p.onFormat(action) }} />
  const switchView = group(s.view, <>
    {button(s.sourceView, 'file-code', () => p.onView('source'), { id: 'latex-view-source', pressed: p.view === 'source' })}
    {button(s.splitView, 'split-vertical', () => p.onView('split'), { id: 'latex-view-split', pressed: p.view === 'split', disabled: p.splitDisabled })}
    {button(s.pdfView, 'file-pdf', () => p.onView('pdf'), { id: 'latex-view-pdf', pressed: p.view === 'pdf' })}
  </>, 'split-vertical')
  return <div className={`ribbon latex-ribbon ${ribbon.rootClass}`} ref={ribbon.rootRef} inert={p.inert}>
    <div className="ribbon-tabs" ref={barRef} onDoubleClick={ribbon.onTabsDoubleClick}>
      <div className="latex-quick-actions">
        {button(s.openFolder, 'folder-open', p.onOpen, { quick: true, iconOnly: true, disabled: !p.canOpen })}
        {button(s.save, 'save', p.onSave, { quick: true, iconOnly: true, disabled: !p.canSave, preserveFocus: true, className: p.dirty ? 'latex-save-dirty' : '' })}
        {button(s.undo, 'undo', p.onUndo, { quick: true, iconOnly: true, disabled: !p.canUndo, preserveFocus: true, className: 'latex-quick-history' })}
        {button(s.redo, 'redo', p.onRedo, { quick: true, iconOnly: true, disabled: !p.canRedo, preserveFocus: true, className: 'latex-quick-history' })}
        {p.compiling ? button(s.cancelCompile, 'stop', p.onCancel, { quick: true, id: 'latex-cancel-compile', className: 'latex-build-primary is-compiling' }) :
          button(s.compile, 'play', p.onCompile, { quick: true, id: 'latex-compile', disabled: !p.canCompile, className: 'latex-build-primary' })}
        {button(s.syncToPdf, 'arrow-right', p.onSync, { quick: true, iconOnly: true, id: 'latex-sync-to-pdf', disabled: !p.canSync, tip: p.syncTip, preserveFocus: true })}
      </div>
      <span className="qa-sep" aria-hidden="true" />
      <div className="ribbon-tab-track latex-ribbon-tablist" role="tablist" aria-label={s.tools}>
        {tabs.map(([id, label], i) => <button type="button" role="tab" aria-selected={tab === id} aria-controls="latex-ribbon-panel" id={`latex-ribbon-tab-${id}`}
          tabIndex={tab === id ? 0 : -1} className={`ribbon-tab${tab === id ? ' active' : ''}`} key={id}
          onClick={() => { setTab(id); if (ribbon.collapsed) ribbon.toggle() }} onKeyDown={(event) => {
            const delta = event.key === 'ArrowLeft' ? -1 : event.key === 'ArrowRight' ? 1 : 0
            if (!delta && event.key !== 'Home' && event.key !== 'End') return
            event.preventDefault()
            const next = tabs[event.key === 'Home' ? 0 : event.key === 'End' ? tabs.length - 1 : (i + delta + tabs.length) % tabs.length]![0]
            setTab(next); requestAnimationFrame(() => document.getElementById(`latex-ribbon-tab-${next}`)?.focus())
          }}>{label}</button>)}
      </div>
      <RibbonTabsOverflow hiddenTabs={hiddenTabs} moreLabel={moreLabel} />
      <div className="ribbon-tabs-spacer" />
      <button type="button" className={`ribbon-agent-btn${p.agentOpen ? ' active' : ''}`} data-testid="agent-toggle"
        data-tip={s.agent} aria-label={s.agent} aria-controls="latex-agent-dock" aria-pressed={p.agentOpen} onClick={p.onAgent}>
        <V2Icon name="sparkles" size={15} /><span>Agent</span>
      </button>
      <button type="button" className={ribbon.collapsed ? 'ribbon-expand-btn' : 'ribbon-collapse-btn'}
        data-tip={`${ribbon.collapsed ? s.expandRibbon : s.collapseRibbon} (${RIBBON_TOGGLE_SHORTCUT})`}
        aria-label={ribbon.collapsed ? s.expandRibbon : s.collapseRibbon} aria-controls="latex-ribbon-body" aria-expanded={!ribbon.collapsed} onClick={ribbon.toggle}>
        <V2Icon name={ribbon.collapsed ? 'chevron-down' : 'chevron-up'} size={16} />
      </button>
    </div>
    <AdaptiveRibbonBody tabKey={tab} moreLabel={moreLabel} id="latex-ribbon-body">
      <div id="latex-ribbon-panel" className="latex-ribbon-panel" role="tabpanel" aria-labelledby={`latex-ribbon-tab-${tab}`}>
        {tab === 'format' && <>
          {group(formatLabel(lang, 'styles'), menu(formatLabel(lang, 'styles'), ['body', 'title', 'section', 'subsection', 'subsubsection', 'paragraphHeading'], 'body'), 'paragraph')}
          {group(formatLabel(lang, 'text'), <div className="latex-ribbon-stack">
            <div>{menu(formatLabel(lang, 'font'), ['serif', 'sans', 'mono'])}{menu(formatLabel(lang, 'size'), ['tiny', 'small', 'normal', 'large', 'larger', 'huge'], 'normal')}
              {menu(formatLabel(lang, 'color'), ['color:red', 'color:blue', 'color:green', 'color:black'])}</div>
            <div>{formatButton('bold', Bold)}{formatButton('italic', Italic)}{formatButton('underline', Underline)}{formatButton('strike', Strikethrough)}
              <span className="latex-ribbon-sep" aria-hidden="true" />
              {formatButton('emphasis', Highlighter)}{formatButton('subscript', Subscript)}{formatButton('superscript', Superscript)}</div>
          </div>, 'font')}
          {group(formatLabel(lang, 'paragraph'), <div className="latex-ribbon-stack">
            <div>{formatButton('left', AlignLeft)}{formatButton('center', AlignCenter)}{formatButton('right', AlignRight)}
              <span className="latex-ribbon-sep" aria-hidden="true" />
              {formatButton('quote', Quote)}{formatButton('pageBreak', SeparatorHorizontal)}</div>
            <div>{formatButton('bullets', List)}{formatButton('numbered', ListOrdered)}
              <span className="latex-ribbon-sep" aria-hidden="true" />
              {formatButton('inlineMath', Sigma)}{formatButton('displayMath', SquareSigma)}</div>
          </div>, 'align-left')}
        </>}
        {tab === 'insert' && <>
          {group(s.insert, <>
            {formatButton('inlineMath', Sigma)}{formatButton('displayMath', SquareSigma)}{formatButton('pageBreak', SeparatorHorizontal)}
            {button(s.symbols, 'file-code', () => p.onInsert('symbols'), { disabled: !p.canInsert })}
            {button(s.table, 'file', () => p.onInsert('table'), { disabled: !p.canInsert })}
            {button(s.figure, 'file', () => p.onInsert('figure'), { disabled: !p.canInsert })}
            {button(s.bibEntry, 'file-code', () => p.onInsert('bib'), { disabled: !p.canEdit && !p.canManage })}
          </>, 'plus')}
          {group(s.project, <>
            {button(s.template, 'file-code', () => p.onInsert('template'), { disabled: !p.canManage })}
            {button(s.importZip, 'folder-plus', p.onImportZip, { disabled: !p.canOpen })}
            {button(s.exportZip, 'save', p.onExportZip, { disabled: !p.canExport })}
          </>, 'folder-open')}
        </>}
        {tab !== 'insert' && <>
          {group(s.compile, <div className="latex-ribbon-stack">
            <div><span className="latex-ribbon-stack-label" aria-hidden="true">{s.mainFile}</span>
              <span className="latex-main-file" data-testid="latex-main-file"><Dropdown className="latex-ribbon-dropdown" value={p.rootId} ariaLabel={s.mainFile}
                disabled={p.compiling || !p.roots.length} onPick={p.onRoot}
                options={[{ value: '', label: s.selectMainFile }, ...p.roots.map((file) => ({ value: file.id, label: file.relativePath }))]} /></span></div>
            <div><button type="button" className="rb-btn" ref={p.setupRef} data-testid="latex-compiler-setup" aria-label={s.compilerSetup}
              data-tip={p.setupTitle ?? s.compilerSetup} disabled={!p.canSetup} onClick={p.onSetup}><V2Icon name="settings" size={16} /><span>{s.compilerSetup}</span></button>
              {button(s.autoCompile, 'play', p.onAutoCompile, { id: 'latex-auto-compile', tip: s.autoCompileHint, pressed: p.autoCompile, disabled: p.autoCompileDisabled })}
              {button(s.problems, 'warning', p.onDrawer, { pressed: p.drawerOpen })}</div>
          </div>, 'play')}
          {group(s.project, <>
            {button(s.files, 'sidebar', () => p.onSidebar('files'), { id: 'latex-sidebar-toggle', pressed: p.sidebarPanel === 'files' })}
            {button(s.outline, 'outline', () => p.onSidebar('outline'), { id: 'latex-outline-toggle', pressed: p.sidebarPanel === 'outline' })}
            {button(s.bibliography, 'file-code', () => p.onSidebar('bib'), { pressed: p.sidebarPanel === 'bib' })}
          </>, 'sidebar', 'high')}
          {switchView}
        </>}
        {tab === 'view' && group(s.edit, <>
          {button(s.find, 'search', p.onFind)}{button(s.replace, 'search', p.onReplace, { disabled: !p.canEdit })}
          {button(s.comment, 'file-code', p.onComment, { disabled: !p.canEdit, preserveFocus: true })}
          {button(s.saveAll, 'save', p.onSaveAll, { disabled: !p.canExport })}
          {button(s.wrap, 'file-code', p.onWrap, { pressed: p.wrap })}{button(s.mathHover, 'file-code', p.onMath, { pressed: p.math })}
          <span className="latex-font-control"><span aria-hidden="true">{s.fontSize}</span><Dropdown className="latex-ribbon-dropdown" value={String(p.fontSize)}
            ariaLabel={s.fontSize} onPick={(size) => p.onFontSize(Number(size))}
            options={[12, 13, 14, 15, 16, 17, 18, 19, 20].map((size) => ({ value: String(size), label: String(size) }))} /></span>
        </>, 'settings')}
      </div>
    </AdaptiveRibbonBody>
  </div>
}
