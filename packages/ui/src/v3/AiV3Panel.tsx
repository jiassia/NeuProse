import React, { useState, useMemo, useRef, useContext, useEffect, useCallback } from 'react'
import { normalizeLang, type Lang } from '@neuprose/i18n'
import {
  getAiReviewHighlightEnabled,
  setAiReviewHighlightEnabled,
  subscribeAiReviewHighlightEnabled,
} from '../ai-review/review'
import { PanelIcon } from './panel-icons'
import type { AiV3PanelProps, SubagentTask } from './types'
import { tV3Panel } from './i18n/strings-panel'
import { FILE_NAV_SCHEME, fileNavHref } from '../file-nav'
import { AiV3ConversationMenu } from './AiV3ConversationMenu'
import { AiV3MessageList } from './AiV3MessageList'
import { AiV3SubagentCatalog, AiV3SubagentTranscriptDrawer } from './AiV3SubagentCatalog'
import { AiV3Composer } from './AiV3Composer'
import { AgentAttachmentRail } from './AgentAttachmentRail'
import { AiV3GlobalSkillsList } from './AiV3GlobalSkillsList'
import { AiV3ExtensionsManager } from './AiV3ExtensionsManager'
import { extensionManagerTitle } from '../i18n/strings-extension-manager'
import { Boxes, Settings } from 'lucide-react'
import {
  AgentDockContext,
  type AgentDockControls,
  type AgentPanelPlacement,
} from './useAiPanelDock'
import './v3.css'
import './v3-context.css'
import './v3-navigation.css'
import './v3-messages.css'
import './v3-docking.css'
import './agent-panel.css'

function resolvePanelLang(propLang?: Lang): Lang {
  if (propLang) return propLang
  if (typeof document !== 'undefined') {
    const raw = document.documentElement.lang?.trim()
    if (raw) return normalizeLang(raw)
  }
  return 'zh'
}

const MENU_ITEM_SELECTOR = '[role="menuitemradio"], [role="menuitemcheckbox"], [role="menuitem"]'

function AgentPositionMenu({
  dock,
  lang,
}: {
  dock: AgentDockControls | null
  lang: Lang
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const [showAiChanges, setShowAiChanges] = useState(() => getAiReviewHighlightEnabled())
  const rootRef = useRef<HTMLDivElement>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)

  useEffect(() => subscribeAiReviewHighlightEnabled(setShowAiChanges), [])

  useEffect(() => {
    if (!open) return
    const dismiss = (event: PointerEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) setOpen(false)
    }
    const keydown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        setOpen(false)
        triggerRef.current?.focus()
      }
    }
    document.addEventListener('pointerdown', dismiss)
    document.addEventListener('keydown', keydown)
    return () => {
      document.removeEventListener('pointerdown', dismiss)
      document.removeEventListener('keydown', keydown)
    }
  }, [open])

  const menuTitle = '更多'
  const showChangesLabel = tV3Panel(lang, 'showAiChanges')
  const options: ReadonlyArray<{ placement: AgentPanelPlacement; label: string }> = [
    { placement: 'left', label: tV3Panel(lang, 'dockLeft') },
    { placement: 'right', label: tV3Panel(lang, 'dockRight') },
    { placement: 'floating', label: tV3Panel(lang, 'dockFloating') },
  ]

  return (
    <div className="ai-v3-position" ref={rootRef}>
      <button
        ref={triggerRef}
        type="button"
        className="ai-v3-icon-btn ai-v3-header-icon-only ai-v3-position-trigger asp-bar-btn"
        title={menuTitle}
        aria-label={menuTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        data-testid="agent-position-menu"
        onClick={() => setOpen((value) => !value)}
        onKeyDown={(event) => {
          if (event.key === 'ArrowDown') {
            event.preventDefault()
            setOpen(true)
            requestAnimationFrame(() =>
              rootRef.current?.querySelector<HTMLButtonElement>(MENU_ITEM_SELECTOR)?.focus(),
            )
          }
        }}
      >
        <PanelIcon name="ellipsis" size={18} />
      </button>
      {open && (
        <div
          role="menu"
          className="ai-v3-position-menu asp-menu asp-menu-down"
          aria-label={menuTitle}
          onKeyDown={(event) => {
            if (
              event.key !== 'ArrowDown' &&
              event.key !== 'ArrowUp' &&
              event.key !== 'Home' &&
              event.key !== 'End'
            )
              return
            event.preventDefault()
            const buttons = Array.from(
              event.currentTarget.querySelectorAll<HTMLButtonElement>(MENU_ITEM_SELECTOR),
            )
            if (!buttons.length) return
            const current = buttons.indexOf(document.activeElement as HTMLButtonElement)
            const next =
              event.key === 'Home'
                ? 0
                : event.key === 'End'
                  ? buttons.length - 1
                  : (current + (event.key === 'ArrowDown' ? 1 : -1) + buttons.length) %
                    buttons.length
            buttons[next]?.focus()
          }}
        >
          {dock && (
            <>
              <div className="asp-menu-label">{tV3Panel(lang, 'panelOptions')}</div>
              {options.map(({ placement, label }) => (
                <button
                  key={placement}
                  type="button"
                  role="menuitemradio"
                  className="asp-menu-item"
                  aria-checked={dock.placement === placement}
                  onClick={() => {
                    dock.moveTo(placement)
                    setOpen(false)
                    triggerRef.current?.focus()
                  }}
                >
                  <span>{label}</span>
                  <span className="ai-v3-menu-check" aria-hidden="true">
                    {dock.placement === placement ? <PanelIcon name="check" size={14} /> : null}
                  </span>
                </button>
              ))}
              <div role="separator" className="ai-v3-menu-divider asp-menu-sep" />
            </>
          )}
          <button
            type="button"
            role="menuitemcheckbox"
            className="asp-menu-item"
            aria-checked={showAiChanges}
            data-testid="agent-toggle-ai-changes"
            onClick={() => {
              const next = !showAiChanges
              setAiReviewHighlightEnabled(next)
              setShowAiChanges(next)
            }}
          >
            <span>{showChangesLabel}</span>
            <span className="ai-v3-menu-check" aria-hidden="true">
              {showAiChanges ? <PanelIcon name="check" size={14} /> : null}
            </span>
          </button>
        </div>
      )}
    </div>
  )
}

const MODULE_KIND_LABELS: Record<string, string> = {
  docs: 'Word',
  sheets: 'Excel',
  slides: 'PPT',
  pdf: 'PDF',
  markdown: 'Markdown',
  latex: 'LaTeX',
  workspace: '知识库',
}

export function AiV3Panel({
  chatOnly = false,
  document: docScope,
  lang: propLang,
  conversations,
  activeConversationId,
  onSelectConversation,
  onCreateConversation,
  workspaceNavigation,
  editTarget,
  activeEditTarget,
  onRenameConversation,
  onArchiveConversation,
  onExportConversation,
  onDeleteConversation,
  scopeQuote,
  quotedMessage,
  onDismissQuotedMessage,
  onBranchFromMessage,
  references = [],
  onRemoveReference,
  onViewReference,
  onLoadReferenceImage,
  messages,
  task,
  runUsage,
  allSubagents = [],
  onStopTask,
  onStopSubtask,
  onLoadSubtaskTranscript,
  onOpenFile,
  onUndoLastAction,
  skillsCatalog,
  attachedSkillIds,
  onToggleSkill,
  skillPreflight,
  composerPrompt,
  onComposerPromptChange,
  onSend,
  busy,
  canSend = true,
  navs,
  onExtensionsChanged,
  onSearchConversations,
  onSearchSkills,
  attachments,
  onPickAttachments,
  onPickDirectory,
  onListTools,
  onRemoveAttachment,
  onOpenModelSettings,
  renderModelPicker,
  bridgeStatus = 'connected',
  bridgeNotice,
  commandMode,
  onChangeCommandMode,
  headerExtra,
  utilityStrip,
  topBanner,
  conversationExtra,
  projectFileTasks,
  onOpenProjectSource,
  bottomBanner,
  open = true,
  onCollapse,
  onExpand,
  hideRail = false,
  className = '',
}: AiV3PanelProps): React.JSX.Element {
  const [skillsModalOpen, setSkillsModalOpen] = useState(false)
  const files = references.filter(ref => ref.attachment && ref.status === 'active')
  const otherReferences = references.filter(ref => !ref.attachment && ref.status === 'active')
  const [extensionsOpen, setExtensionsOpen] = useState(false)
  const extensionsRequest = useRef(false)
  const openExtensions = useCallback(async () => {
    if (extensionsRequest.current) return
    const bridge = (window as Window & {
      agentExtensions?: { openManager?(): Promise<boolean> }
    }).agentExtensions
    if (!bridge?.openManager) {
      setExtensionsOpen(true)
      return
    }
    extensionsRequest.current = true
    try {
      if (!(await bridge.openManager())) setExtensionsOpen(true)
    } catch {
      // Standalone editors do not have a shell-level overlay.
      setExtensionsOpen(true)
    } finally {
      extensionsRequest.current = false
    }
  }, [])
  const [selectedTranscriptChild, setSelectedTranscriptChild] = useState<SubagentTask | null>(null)
  const panelRef = useRef<HTMLElement>(null)
  function suggestPrompt(text: string) {
    const current = composerPrompt.trimEnd()
    onComposerPromptChange(current ? current + '\n' + text : text)
    panelRef.current?.querySelector<HTMLTextAreaElement>('.ai-v3-textarea')?.focus()
  }
  const dock = useContext(AgentDockContext)
  const resolvedLang = resolvePanelLang(propLang)
  const extensionsLabel = extensionManagerTitle(resolvedLang)
  const folder = workspaceNavigation?.view === 'workspace'
    ? workspaceNavigation.workspaces.find(item => item.projectWorkspaceId === workspaceNavigation.projectWorkspaceId) : undefined
  const fileNavigator = navs?.find(item => item.scheme === FILE_NAV_SCHEME)
  const selectedSourcePaths = conversations.find(item => item.conversationId === activeConversationId)?.sourceSelection?.paths
  const attachmentActions = { lang: resolvedLang, load: onLoadReferenceImage, open: onViewReference, remove: onRemoveReference }
  const settingsLabel = resolvedLang === 'zh' || resolvedLang === 'zh-TW' ? '设置' : 'Settings'
  const catalogSubagents = allSubagents.length > 0 ? allSubagents : (task?.subagents ?? [])
  const kindLabel = folder && docScope.kind === 'workspace' ? tV3Panel(resolvedLang, 'folderHeader') : docScope.documentId
    ? (MODULE_KIND_LABELS[docScope.kind] ?? docScope.kind)
    : '连接中'

  const attachedSkillItems = useMemo(
    () =>
      attachedSkillIds
        .map((id) => {
          const item = skillsCatalog.find((s) => s.skillId === id)
          return item ? { id: item.skillId, name: item.name } : null
        })
        .filter((item): item is { id: string; name: string } => item !== null),
    [attachedSkillIds, skillsCatalog],
  )

  return (
    <>
      {!open && !hideRail && (
        <div className={`ai-v3-panel-collapsed ${className}`}>
          <button
            type="button"
            className="ai-v3-icon-btn"
            onClick={onExpand}
            title="展开 Neuprose 面板"
            aria-label="展开 Neuprose 面板"
          >
            <PanelIcon name="sidebar" size={17} />
          </button>
        </div>
      )}
      <aside
        ref={panelRef}
        className={`ai-v3-panel asp-panel ${className}`}
        aria-label="Neuprose 面板"
        data-testid="agent-runtime-panel"
        data-agent-module={docScope.kind || 'workspace'}
        data-open={open ? 'true' : 'false'}
        aria-hidden={!open}
        inert={!open ? true : undefined}
      >
        <header className="ai-v3-header asp-bar">
          <div className="asp-bar-row">
            {dock && (
              <button
                type="button"
                className="ai-v3-drag-handle asp-grabber"
                data-testid="agent-drag-handle"
                title="拖动面板"
                aria-label="拖动面板；也可在“更多”菜单中选择位置"
                onPointerDown={dock.beginDrag}
              >
                <PanelIcon name="grabber" size={14} />
              </button>
            )}
            <div className="asp-bar-title">
              <AiV3ConversationMenu
                lang={resolvedLang}
                activeConversationId={activeConversationId}
                conversations={conversations}
                onSelectConversation={onSelectConversation}
                onCreateConversation={onCreateConversation}
                workspaceNavigation={workspaceNavigation}
                onWritingPrompt={suggestPrompt}
                {...(onSearchConversations ? { onSearch: onSearchConversations } : {})}
                {...(onRenameConversation ? { onRenameConversation } : {})}
                {...(onArchiveConversation ? { onArchiveConversation } : {})}
                {...(onExportConversation ? { onExportConversation } : {})}
                {...(onDeleteConversation ? { onDeleteConversation } : {})}
              />
              <div className="asp-bar-subtitle" title={folder?.directory ?? (docScope.title || kindLabel)}>
                <span className={`ai-v3-doc-kind-badge asp-kind kind-${docScope.kind || 'workspace'}`}>{kindLabel}</span>
                {(folder || docScope.title) && <span className="ai-v3-header-doc-name asp-doc-name">{folder ? [folder.title, folder.unavailable ? tV3Panel(resolvedLang, 'folderUnavailable') : '', docScope.kind === 'workspace' ? '' : docScope.title].filter(Boolean).join(' / ') : docScope.title}</span>}
              </div>
            </div>
            <div className="ai-v3-header-actions asp-bar-actions">
              {!chatOnly && <AiV3SubagentCatalog
                subagents={catalogSubagents}
                lang={resolvedLang}
                selectedChild={selectedTranscriptChild}
                onSelectChild={setSelectedTranscriptChild}
                onStopSubtask={onStopSubtask}
                onLoadTranscript={onLoadSubtaskTranscript}
                onOpenFile={onOpenFile}
                renderDrawer={false}
              />}
              {headerExtra}
              <button
                type="button"
                className="ai-v3-icon-btn ai-v3-header-icon-only asp-bar-btn"
                onClick={onCreateConversation}
                title="新对话"
                aria-label="新对话"
                data-testid="agent-conversation-new"
              >
                <PanelIcon name="compose" size={17} />
              </button>
              {!chatOnly && <button
                type="button"
                className="ai-v3-icon-btn ai-v3-header-icon-only asp-bar-btn"
                onClick={() => void openExtensions()}
                title={extensionsLabel}
                aria-label={extensionsLabel}
                aria-haspopup="dialog"
                data-testid="agent-extensions"
              >
                <Boxes size={17} aria-hidden="true" />
              </button>}
              {onOpenModelSettings && (
                <button
                  type="button"
                  className="ai-v3-icon-btn asp-bar-btn asp-bar-settings"
                  onClick={() => void onOpenModelSettings()}
                  title={settingsLabel}
                  aria-label={settingsLabel}
                  aria-haspopup="dialog"
                  data-testid="agent-settings"
                >
                  <Settings size={16} strokeWidth={1.75} aria-hidden="true" />
                  <span>{settingsLabel}</span>
                </button>
              )}
              <AgentPositionMenu dock={dock} lang={resolvedLang} />
              {onCollapse && (
                <button
                  type="button"
                  className="ai-v3-icon-btn ai-v3-header-icon-only asp-bar-btn"
                  onClick={onCollapse}
                  title="收起面板"
                  aria-label="收起面板"
                >
                  <PanelIcon name="sidebar" size={17} />
                </button>
              )}
            </div>
          </div>
        </header>


        {(bridgeNotice || bridgeStatus !== 'connected') && (
          <div
            className="ai-v3-bridge-status-bar asp-banner"
            role={bridgeStatus === 'error' ? 'alert' : 'status'}
            data-testid="agent-notice"
          >
            <span>{bridgeNotice || '正在连接 AI 服务'}</span>
          </div>
        )}


        {otherReferences.length > 0 && (
          <div className="ai-v3-references-bar asp-refs" aria-label="已引用资料">
            {otherReferences.map((ref) => (
              <div key={ref.referenceId} className="ai-v3-ref-chip asp-chip" title={ref.title}>
                <span>{ref.title}</span>
                {onViewReference &&
                  ref.status === 'active' &&
                  ref.sourceKind === 'document-snapshot' &&
                  /\.(?:png|jpe?g|gif|webp)$/i.test(ref.title.trim()) && (
                    <button
                      type="button"
                      className="ai-v3-msg-action-btn"
                      onClick={() => onViewReference(ref.referenceId)}
                    >
                      查看
                    </button>
                  )}
                {onRemoveReference && ref.status === 'active' && (
                  <button
                    type="button"
                    className="ai-v3-ref-chip-remove"
                    onClick={() => onRemoveReference(ref.referenceId)}
                    title="移除引用"
                    aria-label="移除引用"
                  >
                    <PanelIcon name="xmark" size={11} />
                  </button>
                )}
              </div>
            ))}
          </div>
        )}


        {utilityStrip}


        {topBanner}


        <AiV3MessageList
          documentId={docScope.documentId}
          documentKind={docScope.kind}
          conversationId={activeConversationId}
          messages={messages}
          runUsage={runUsage}
          renderAttachments={runId => <AgentAttachmentRail history files={files.filter(ref => ref.attachment?.runId === runId)} {...attachmentActions} />}
          conversationExtra={<>{conversationExtra}{projectFileTasks?.map(item => (
            <details key={item.taskId} className="ai-v3-project-files">
              <summary>{tV3Panel(resolvedLang, 'folderTaskFiles')} · {item.title}</summary>
              <ul>{item.projectFiles?.map(file => (
                <li key={JSON.stringify([file.path, file.version, file.anchor, file.saved])}>
                  {tV3Panel(resolvedLang, file.saved ? 'folderSavedFile' : 'folderReadFile')}{' '}
                  {onOpenProjectSource && !file.saved && ((/\.pdf$/i.test(file.name) && /^p\. [1-9]\d*$/.test(file.anchor)) ||
                    (/\.docx$/i.test(file.name) && file.anchor.startsWith('quote: ')) ||
                    (/\.xlsx$/i.test(file.name) && file.anchor.includes('!'))) ? <button type="button" className="ai-v3-utility-pill"
                    onClick={() => onOpenProjectSource(file)}>{file.name}</button>
                    : onOpenFile || fileNavigator ? <button type="button" className="ai-v3-utility-pill"
                    onClick={() => onOpenFile ? onOpenFile(file.path) : fileNavigator?.onNavigate(fileNavHref(file.path))}>{file.name}</button> : file.name}
                  <small title={file.version}>{[file.anchor, file.version.slice(0, 18)].filter(Boolean).join(' · ')}</small>
                </li>
              ))}</ul>
            </details>
          ))}</>}
          lang={resolvedLang}
          allSubagents={catalogSubagents}
          {...(task ? { task } : {})}
          {...(onStopTask ? { onStopTask } : {})}
          {...(onStopSubtask ? { onStopSubtask } : {})}
          onOpenTranscript={setSelectedTranscriptChild}
          {...(onOpenFile ? { onOpenFile } : {})}
          onPromptSuggestion={suggestPrompt}
          {...(folder && !folder.unavailable ? { folderTitle: folder.title } : {})}
          {...(navs ? { navs } : {})}
          {...(onUndoLastAction ? { onUndo: onUndoLastAction } : {})}
          {...(onBranchFromMessage ? { onBranchFromMessage } : {})}
        />


        {bottomBanner}
        {selectedSourcePaths && (
          <details className="ai-v3-project-files" data-testid="selected-source-list">
            <summary>{tV3Panel(resolvedLang, 'selectedSourceList')}</summary>
            <ul>{selectedSourcePaths.map(path =>
              <li key={path}>{path}</li>)}</ul>
          </details>
        )}


        <AiV3Composer
          fileRail={<AgentAttachmentRail files={files.filter(ref => !ref.attachment?.runId)} {...attachmentActions} />}
          prompt={composerPrompt}
          onPromptChange={onComposerPromptChange}
          onSend={onSend}
          {...(onStopTask ? { onStop: onStopTask } : {})}
          busy={busy}
          disabled={!canSend}
          editTarget={editTarget}
          activeEditTarget={activeEditTarget}
          {...(folder && !folder.unavailable
            ? { workspaceScopeLabel: tV3Panel(resolvedLang, 'workspaceTargetScope', { name: folder.title }) }
            : {})}
          {...(scopeQuote ? { scopeQuote } : {})}
          {...(quotedMessage ? { quotedMessage } : {})}
          {...(onDismissQuotedMessage ? { onDismissQuotedMessage } : {})}
          {...(attachments ? { attachments } : {})}
          {...(onPickAttachments ? { onPickAttachments } : {})}
          {...(onPickDirectory ? { onPickDirectory } : {})}
          {...(onRemoveAttachment ? { onRemoveAttachment } : {})}
          attachedSkills={attachedSkillItems}
          onRemoveSkill={onToggleSkill}
          {...(!chatOnly ? { onOpenSkillsModal: () => setSkillsModalOpen(true) } : {})}
          {...(renderModelPicker ? { renderModelPicker } : {})}
          {...(onListTools ? { onListTools } : {})}
          documentKind={docScope.documentId ? docScope.kind : 'workspace'}
          {...(!chatOnly ? { onOpenExtensions: () => void openExtensions() } : {})}
          lang={resolvedLang}
          {...(commandMode ? { commandMode } : {})}
          {...(onChangeCommandMode ? { onChangeCommandMode } : {})}
          promptScopeKey={activeConversationId ?? undefined}
        />

        {skillsModalOpen && (
          <AiV3GlobalSkillsList
            currentDocumentKind={docScope.kind}
            catalog={skillsCatalog}
            attachedSkillIds={attachedSkillIds}
            onToggleSkill={onToggleSkill}
            {...(skillPreflight ? { preflight: skillPreflight } : {})}
            onClose={() => setSkillsModalOpen(false)}
            {...(onSearchSkills ? { onSearch: onSearchSkills } : {})}
          />
        )}
        {open && extensionsOpen && (
          <AiV3ExtensionsManager
            documentKind={docScope.kind}
            lang={resolvedLang}
            onClose={() => setExtensionsOpen(false)}
            {...(onExtensionsChanged ? { onChanged: onExtensionsChanged } : {})}
          />
        )}
        <AiV3SubagentTranscriptDrawer
          selectedChild={selectedTranscriptChild}
          lang={resolvedLang}
          onClose={() => setSelectedTranscriptChild(null)}
          onLoadTranscript={onLoadSubtaskTranscript}
          onOpenFile={onOpenFile}
        />
      </aside>
    </>
  )
}
