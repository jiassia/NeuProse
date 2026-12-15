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
import { AiV3ConversationMenu, type ScopeMenuHandle } from './AiV3ConversationMenu'
import { AiV3MessageList } from './AiV3MessageList'
import { AiV3SubagentCatalog, AiV3SubagentTranscriptDrawer } from './AiV3SubagentCatalog'
import { AiV3Composer } from './AiV3Composer'
import { useAttachmentTransfer } from './useAttachmentTransfer'
import { AgentAttachmentRail, useAttachmentPreviews } from './AgentAttachmentRail'
import { AiV3GlobalSkillsList } from './AiV3GlobalSkillsList'
import { AiV3ExtensionsManager } from './AiV3ExtensionsManager'
import { extensionManagerTitle } from '../i18n/strings-extension-manager'
import { AgentStarters } from './AgentStarters'
import { Boxes, History, Settings, SquarePen, X } from 'lucide-react'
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

export function resolvePanelLang(propLang?: Lang): Lang {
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
  onCheckpoints,
}: {
  onCheckpoints?: (() => void) | undefined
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

  const menuTitle = tV3Panel(lang, 'agentMore')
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
          {onCheckpoints && (
            <button type="button" className="asp-menu-item" role="menuitem" onClick={() => {
              setOpen(false)
              triggerRef.current?.focus()
              onCheckpoints()
            }}>
              <History size={16} aria-hidden="true" />
              {tV3Panel(lang, 'agentCheckpoints')}
            </button>
          )}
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
}

const MessageFeed = React.memo(AiV3MessageList)
const noSubagents: readonly SubagentTask[] = []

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
  importing,
  onImportAttachments,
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
  composerStart,
  onCheckpoints,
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
  const files = useMemo(() => references.filter(ref => ref.attachment && ref.status === 'active'), [references])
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
  const scopeMenuRef = useRef<ScopeMenuHandle>(null)
  const panelRef = useRef<HTMLElement>(null)
  // The document ribbon preserves editor focus on pointer down. Transfer it
  // only on opening, never when restoring an already-visible sidebar at startup.
  const wasOpen = useRef(open)
  React.useLayoutEffect(() => {
    const opening = open && !wasOpen.current
    wasOpen.current = open
    if (!opening) return
    const previous = document.activeElement
    const frame = requestAnimationFrame(() => {
      if (document.activeElement === previous || document.activeElement === document.body)
        panelRef.current?.querySelector<HTMLTextAreaElement>('.asp-input')?.focus({ preventScroll: true })
    })
    return () => cancelAnimationFrame(frame)
  }, [open])
  const lastSuggestion = useRef<{ conversation: string; before: string; result: string } | null>(null)
  function focusComposer(caret?: number) {
    const input = panelRef.current?.querySelector<HTMLTextAreaElement>('.asp-input')
    input?.focus()
    if (input) input.setSelectionRange(caret ?? input.value.length, caret ?? input.value.length)
  }
  const selected = lastSuggestion.current?.conversation === activeConversationId &&
    lastSuggestion.current.result === composerPrompt ? lastSuggestion.current : null
  function suggestPrompt(text: string) {
    const before = selected?.before ?? composerPrompt
    const prefix = before && !before.endsWith('\n') ? before + '\n' : before
    const result = prefix + text
    const undo = result === selected?.result
    lastSuggestion.current = undo ? null : { conversation: activeConversationId, before, result }
    onComposerPromptChange(undo ? before : result)
    requestAnimationFrame(() => focusComposer())
  }
  const intentLines = composerStart ? composerPrompt.split('\n') : []
  function toggleIntent(instruction: string) {
    const index = intentLines.lastIndexOf(instruction)
    const input = panelRef.current?.querySelector<HTMLTextAreaElement>('.asp-input')
    const caret = input?.selectionStart ?? composerPrompt.length
    const next = index >= 0
      ? intentLines.filter((_, i) => i !== index).join('\n')
      : `${composerPrompt}\n${instruction}`
    const removedFrom = index > 0
      ? intentLines.slice(0, index).join('\n').length
      : 0
    const nextCaret = index < 0 || caret <= removedFrom
      ? caret
      : Math.max(removedFrom, caret - (composerPrompt.length - next.length))
    onComposerPromptChange(next)
    requestAnimationFrame(() => focusComposer(nextCaret))
  }
  const dock = useContext(AgentDockContext)
  const resolvedLang = resolvePanelLang(propLang)
  const transfer = useAttachmentTransfer(resolvedLang, activeConversationId, open, onImportAttachments)
  const previews = useAttachmentPreviews(files, docScope.documentId, activeConversationId)
  const draftFiles = useMemo(() => files.filter(ref => !ref.pendingMessageId && !ref.attachment?.runId), [files])
  const draftImages = draftFiles.filter(file => file.attachment?.image)
  // Steering an active turn accepts text only. Keep new files with their draft until the next turn.
  const waitingForTurn = busy && draftFiles.length > 0
  const attachmentNotice = transfer.error || (transfer.pending || importing ? tV3Panel(resolvedLang, 'agentAttaching')
    : waitingForTurn ? tV3Panel(resolvedLang, 'agentAttachNextTurn') : '')
  const extensionsLabel = extensionManagerTitle(resolvedLang)
  const folder = workspaceNavigation?.view === 'workspace'
    ? workspaceNavigation.workspaces.find(item => item.projectWorkspaceId === workspaceNavigation.projectWorkspaceId) : undefined
  const starting = messages.length === 0 && !task && !busy
  const starterScope = docScope.kind === 'workspace' && folder && !folder.unavailable ? 'folder' : docScope.kind
  const fileNavigator = navs?.find(item => item.scheme === FILE_NAV_SCHEME)
  const selectedSourcePaths = conversations.find(item => item.conversationId === activeConversationId)?.sourceSelection?.paths
  const attachmentActions = {
    lang: resolvedLang, previews, load: onLoadReferenceImage, open: onViewReference,
    remove: onRemoveReference && ((id: string) => {
      onRemoveReference(id)
      panelRef.current?.querySelector<HTMLTextAreaElement>('.asp-input')?.focus({ preventScroll: true })
    }),
  }
  const historyAttachments = useMemo(() => {
    if (!files.length) return undefined
    const owners = new Map<string, string>()
    for (const msg of messages) {
      if (msg.role === 'user' && msg.runId && !owners.has(msg.runId)) owners.set(msg.runId, msg.id)
    }
    const byMessage = new Map<string, typeof files>()
    for (const file of files) {
      const runId = file.attachment?.runId
      const id = file.pendingMessageId ?? (runId && owners.get(runId))
      if (!id) continue
      const group = byMessage.get(id) ?? []
      group.push(file)
      byMessage.set(id, group)
    }
    return (messageId: string) => {
      const group = byMessage.get(messageId)
      return group ? <AgentAttachmentRail history files={group} lang={resolvedLang} previews={previews}
        load={onLoadReferenceImage} open={onViewReference} remove={group[0]?.pendingMessageId ? undefined : onRemoveReference} /> : null
    }
  }, [files, messages, previews, resolvedLang, onLoadReferenceImage, onViewReference, onRemoveReference])
  const settingsLabel = tV3Panel(resolvedLang, 'agentSettings')
  const catalogSubagents = allSubagents.length > 0 ? allSubagents : (task?.subagents ?? noSubagents)
  const kindLabel = docScope.kind === 'workspace'
    ? tV3Panel(resolvedLang, folder ? 'folderHeader' : 'agentStarred')
    : MODULE_KIND_LABELS[docScope.kind] ?? docScope.kind
  const scopeName = docScope.kind === 'workspace'
    ? kindLabel
    : editTarget === null ? tV3Panel(resolvedLang, 'agentNoTarget') : docScope.title || kindLabel
  const modelNotice = bridgeNotice === '当前提供商缺少 API Key。'
    ? tV3Panel(resolvedLang, 'agentMissingKey')
    : bridgeNotice === '请先配置当前提供商的模型。' ? tV3Panel(resolvedLang, 'agentMissingModel') : undefined
  const canConfigure = !!modelNotice && !!onOpenModelSettings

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
            title={tV3Panel(resolvedLang, 'agentExpand')}
            aria-label={tV3Panel(resolvedLang, 'agentExpand')}
          >
            <PanelIcon name="sidebar" size={17} />
          </button>
        </div>
      )}
      <aside
        ref={panelRef}
        {...transfer.handlers}
        className={`ai-v3-panel asp-panel ${className}`}
        aria-label={tV3Panel(resolvedLang, 'agentPanel')}
        data-testid="agent-runtime-panel"
        data-agent-conversation={activeConversationId}
        data-menu-bounds=""
        data-agent-module={docScope.kind || 'workspace'}
        data-start={starting}
        data-open={open ? 'true' : 'false'}
        aria-hidden={!open}
        inert={!open ? true : undefined}
      >
        {transfer.hover && <div className="asp-file-drop">{tV3Panel(resolvedLang, 'agentAttachDrop')}</div>}
        <header className="ai-v3-header asp-bar">
          <div className="asp-bar-row">
            {dock && (
              <button
                type="button"
                className="ai-v3-drag-handle asp-grabber"
                data-testid="agent-drag-handle"
                title={tV3Panel(resolvedLang, 'agentDrag')}
                aria-label={tV3Panel(resolvedLang, 'agentDragHint')}
                onPointerDown={dock.beginDrag}
              >
                <PanelIcon name="grabber" size={14} />
              </button>
            )}
            <div className="asp-bar-title">
              <AiV3ConversationMenu
                scopeMenuRef={scopeMenuRef}
                lang={resolvedLang}
                homeScope={docScope.kind === 'workspace'}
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
            </div>
            <div className="ai-v3-header-actions asp-bar-actions">
              <button type="button" className="ai-v3-icon-btn asp-bar-btn asp-bar-new" disabled={workspaceNavigation?.pending}
                onClick={() => { onCreateConversation(); requestAnimationFrame(() => focusComposer()) }}
                title={tV3Panel(resolvedLang, 'agentNew')} aria-label={tV3Panel(resolvedLang, 'agentNew')}
                data-testid="agent-conversation-new">
                <SquarePen size={16} strokeWidth={1.75} aria-hidden="true" />
              </button>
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
              {!chatOnly && <button
                type="button"
                className="ai-v3-icon-btn ai-v3-header-icon-only asp-bar-btn"
                onClick={() => void openExtensions()}
                title={extensionsLabel}
                aria-label={extensionsLabel}
                aria-haspopup="dialog"
                data-testid="agent-extensions"
              >
                <Boxes size={17} strokeWidth={1.65} aria-hidden="true" />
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
              <AgentPositionMenu dock={dock} lang={resolvedLang} onCheckpoints={onCheckpoints} />
              {onCollapse && (
                <button
                  type="button"
                  className="ai-v3-icon-btn ai-v3-header-icon-only asp-bar-btn"
                  onClick={onCollapse}
                  data-testid="agent-collapse"
                  title={tV3Panel(resolvedLang, 'agentClose')}
                  aria-label={tV3Panel(resolvedLang, 'agentClose')}
                >
                  <X size={17} aria-hidden="true" />
                </button>
              )}
            </div>
          </div>
        </header>


        {(bridgeNotice || bridgeStatus !== 'connected') && (
          <div
            className="ai-v3-bridge-status-bar asp-banner"
            role={bridgeStatus === 'error' ? 'alert' : 'status'}
            data-menu-header=""
            data-testid="agent-notice"
          >
            <span>{modelNotice || bridgeNotice || tV3Panel(resolvedLang, bridgeStatus === 'error' ? 'agentOffline' : 'agentWaiting')}</span>
            {canConfigure && (
              <button type="button" onClick={() => void onOpenModelSettings()} data-testid="agent-setup">
                {tV3Panel(resolvedLang, 'agentConfigure')}
              </button>
            )}
          </div>
        )}


        {otherReferences.length > 0 && (
          <div className="ai-v3-references-bar asp-refs" aria-label={tV3Panel(resolvedLang, 'agentRefs')}>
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
                      {tV3Panel(resolvedLang, 'agentView')}
                    </button>
                  )}
                {onRemoveReference && ref.status === 'active' && (
                  <button
                    type="button"
                    className="ai-v3-ref-chip-remove"
                    onClick={() => onRemoveReference(ref.referenceId)}
                    title={tV3Panel(resolvedLang, 'agentRemoveRef')}
                    aria-label={tV3Panel(resolvedLang, 'agentRemoveRef')}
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


        <MessageFeed
          documentId={docScope.documentId}
          documentKind={docScope.kind}
          conversationId={activeConversationId}
          messages={messages}
          runUsage={runUsage}
          {...(historyAttachments ? { renderAttachments: historyAttachments } : {})}
          conversationExtra={!projectFileTasks?.length ? conversationExtra : <>{conversationExtra}{projectFileTasks?.map(item => (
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
          onOpenScope={workspaceNavigation ? button => scopeMenuRef.current?.openScope(button) : undefined}
          heading={starting ? composerStart?.heading ?? tV3Panel(resolvedLang,
            docScope.kind === 'workspace' ? 'agentStart' : 'agentDocumentStart') : undefined}
          placeholder={starting ? composerStart?.placeholder : undefined}
          starters={starting && (
            <AgentStarters
              scope={composerStart?.starterScope ?? starterScope}
              lang={resolvedLang}
              onPick={composerStart ? toggleIntent : suggestPrompt}
              isSelected={instruction => composerStart
                ? intentLines.includes(instruction)
                : Boolean(selected?.result.endsWith(instruction))}
            />
          )}
          fileRail={<>
            {attachmentNotice && (
              <div className="asp-file-notice" role={transfer.error ? 'alert' : 'status'}>
                {attachmentNotice}
              </div>
            )}
            <AgentAttachmentRail files={draftFiles} {...attachmentActions} />
          </>}
          attachmentPrompt={draftFiles.length ? tV3Panel(resolvedLang,
            draftFiles.length === draftImages.length ? 'agentDescribeImages' : 'agentReadFiles') : undefined}
          prompt={composerPrompt}
          onPromptChange={onComposerPromptChange}
          onSend={transfer.pending || waitingForTurn ? () => {} : onSend}
          {...(onStopTask ? { onStop: onStopTask } : {})}
          stopping={task?.status === 'stopping'}
          busy={busy}
          disabled={!canSend || transfer.pending || waitingForTurn}
          scopeName={folder?.unavailable ? tV3Panel(resolvedLang, 'folderUnavailable') : scopeName}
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
