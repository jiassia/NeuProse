import React, { useState, useMemo, useRef, useEffect, useId, useCallback } from 'react'
import { ChevronDown } from 'lucide-react'
import type { ConversationRecord, WorkspaceNavigation } from './types'
import type { Lang } from '@neuprose/i18n'
import type { AgentWorkspaceProjection } from '../../../agent-runtime/src/ui-contracts'
import { tV3Panel } from './i18n/strings-panel'
import { WorkspaceSourceSelection } from './WorkspaceSourceSelection'
import { WorkspaceFacts } from './WorkspaceFacts'
import { WorkspaceWritingStyle } from './WorkspaceWritingStyle'
import { WorkspaceReviews } from './WorkspaceReviews'
import { DisclosureSummary } from './WorkspaceDisclosure'
import { Dropdown } from '../dropdown'
import { V2Icon } from '../v2-sprite'

export interface AiV3ConversationMenuProps {
  readonly lang?: Lang

  readonly activeConversationId: string

  readonly conversations: readonly ConversationRecord[]

  readonly onSelectConversation: (conversationId: string) => void

  readonly onCreateConversation: () => void
  readonly workspaceNavigation?: WorkspaceNavigation | undefined
  readonly onWritingPrompt?: (prompt: string) => void
  readonly onSearch?: ((query: string, includeArchived: boolean) => void) | undefined

  readonly onRenameConversation?: ((conversationId: string, newTitle: string) => void) | undefined

  readonly onArchiveConversation?: ((conversationId: string, archived: boolean) => void) | undefined

  readonly onExportConversation?:
    ((conversationId: string, format: 'markdown' | 'json') => void) | undefined

  readonly onDeleteConversation?: ((conversationId: string) => void) | undefined
}

/** Upper bound for the popover; the real limit is the space left inside the Agent panel. */
const MAX_POPOVER_HEIGHT = 640

function relativeTime(value: string, lang: Lang, now: number): string {
  const time = Date.parse(value)
  if (!Number.isFinite(time)) return ''
  const seconds = (time - now) / 1000
  const abs = Math.abs(seconds)
  try {
    const format = new Intl.RelativeTimeFormat(lang, { numeric: 'auto' })
    if (abs < 45) return format.format(0, 'second')
    if (abs < 3600) return format.format(Math.round(seconds / 60), 'minute')
    if (abs < 86400) return format.format(Math.round(seconds / 3600), 'hour')
    if (abs < 7 * 86400) return format.format(Math.round(seconds / 86400), 'day')
    return new Date(time).toLocaleDateString(lang)
  } catch {
    return new Date(time).toLocaleString()
  }
}

function prefersReducedMotion(): boolean {
  return typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches === true
}

function WorkspaceBrief({ folder, lang, pending, open, onToggle, onSave }: {
  folder: AgentWorkspaceProjection
  lang: Lang
  pending: boolean
  open: boolean
  onToggle: (open: boolean) => void
  onSave: ((projectWorkspaceId: string, brief: string, previous: string) => void) | undefined
}) {
  const saved = folder.brief ?? ''
  const [draft, setDraft] = useState(saved)
  const dirty = draft !== saved
  const label = tV3Panel(lang, 'folderBrief')
  const preview = saved.trim().split(/\r?\n/, 1)[0]
  return (
    <details
      className="ai-v3-workspace-facts ai-v3-workspace-brief"
      open={open}
      onToggle={(event) => onToggle(event.currentTarget.open)}
    >
      <DisclosureSummary
        icon="notes"
        label={label}
        meta={open ? undefined : dirty ? tV3Panel(lang, 'folderBriefUnsaved') : preview}
      />
      <form
        className="ai-v3-disclosure-body"
        onSubmit={(event) => {
          event.preventDefault()
          const brief = new FormData(event.currentTarget).get('brief')
          if (typeof brief === 'string') onSave?.(folder.projectWorkspaceId, brief, saved)
        }}
      >
        <textarea
          name="brief"
          className="as-v2-input as-v2-input--compact"
          aria-label={label}
          rows={3}
          maxLength={6000}
          value={draft}
          onChange={(event) => setDraft(event.target.value)}
        />
        <div className="ai-v3-disclosure-actions">
          <span className={`ai-v3-brief-state${dirty ? ' is-dirty' : ''}`} role="status">
            {dirty ? (
              <>
                <span className="ai-v3-brief-dot" aria-hidden="true" />
                {tV3Panel(lang, 'folderBriefUnsaved')}
              </>
            ) : saved ? (
              <>
                <V2Icon name="check" size={12} aria-hidden="true" />
                {tV3Panel(lang, 'folderBriefSaved')}
              </>
            ) : null}
          </span>
          <button type="submit" className="as-v2-btn as-v2-btn--sm is-primary" disabled={pending || !dirty}>
            {tV3Panel(lang, 'saveFolderBrief')}
          </button>
        </div>
      </form>
    </details>
  )
}

export function AiV3ConversationMenu({
  lang = 'zh',
  activeConversationId,
  conversations,
  onSelectConversation,
  onCreateConversation,
  workspaceNavigation,
  onWritingPrompt,
  onSearch,
  onRenameConversation,
  onArchiveConversation,
  onExportConversation,
  onDeleteConversation,
}: AiV3ConversationMenuProps): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const [closing, setClosing] = useState(false)
  const [searchQuery, setSearchQuery] = useState('')
  const [includeArchived, setIncludeArchived] = useState(false)
  const [renamingId, setRenamingId] = useState<string | null>(null)
  const [renameText, setRenameText] = useState('')
  const [deletingId, setDeletingId] = useState<string | null>(null)
  const [briefOpen, setBriefOpen] = useState(false)
  const [now, setNow] = useState(() => Date.now())
  const [availableHeight, setAvailableHeight] = useState<number | undefined>()
  const menuRef = useRef<HTMLDivElement | null>(null)
  const triggerRef = useRef<HTMLButtonElement | null>(null)
  const searchRef = useRef<HTMLInputElement | null>(null)
  const closeTimer = useRef<number | undefined>(undefined)
  const popoverId = useId()
  const visible = open && !closing

  const finishClose = useCallback(() => {
    window.clearTimeout(closeTimer.current)
    closeTimer.current = undefined
    setOpen(false)
    setClosing(false)
  }, [])

  /** Plays the shared `as-pop-out` exit (160ms) before unmounting; reduced motion closes at once. */
  const beginClose = useCallback(() => {
    setRenamingId(null)
    setDeletingId(null)
    if (prefersReducedMotion()) {
      finishClose()
      return
    }
    setClosing(true)
    window.clearTimeout(closeTimer.current)
    closeTimer.current = window.setTimeout(finishClose, 200)
  }, [finishClose])

  useEffect(() => () => window.clearTimeout(closeTimer.current), [])

  const openMenu = () => {
    window.clearTimeout(closeTimer.current)
    setClosing(false)
    setNow(Date.now())
    setOpen(true)
  }

  useEffect(() => {
    if (!visible) return

    const handleClickOutside = (event: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(event.target as Node)) beginClose()
    }
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== 'Escape') return
      event.preventDefault()
      if (deletingId) {
        setDeletingId(null)
        searchRef.current?.focus()
        return
      }
      if (renamingId) {
        setRenamingId(null)
        searchRef.current?.focus()
        return
      }
      beginClose()
      triggerRef.current?.focus()
    }
    window.addEventListener('mousedown', handleClickOutside)
    window.addEventListener('keydown', handleKeyDown)
    return () => {
      window.removeEventListener('mousedown', handleClickOutside)
      window.removeEventListener('keydown', handleKeyDown)
    }
  }, [visible, deletingId, renamingId, beginClose])

  useEffect(() => {
    if (!open) return
    const panel = menuRef.current?.closest<HTMLElement>('.ai-v3-panel')
    const header = menuRef.current?.closest<HTMLElement>('.ai-v3-header')
    if (!panel || !header) return

    const updateAvailableHeight = () => {
      const panelRect = panel.getBoundingClientRect()
      const headerRect = header.getBoundingClientRect()
      if (panelRect.height > 0 && headerRect.height > 0) {
        const room = Math.min(panelRect.bottom, window.innerHeight) - headerRect.bottom - 14
        setAvailableHeight(Math.min(MAX_POPOVER_HEIGHT, Math.max(0, room)))
      }
    }
    updateAvailableHeight()
    const observer =
      typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(updateAvailableHeight)
    observer?.observe(panel)
    observer?.observe(header)
    window.addEventListener('resize', updateAvailableHeight)
    return () => {
      observer?.disconnect()
      window.removeEventListener('resize', updateAvailableHeight)
    }
  }, [open])

  const activeConversation = useMemo(
    () => conversations.find((item) => item.conversationId === activeConversationId),
    [conversations, activeConversationId],
  )

  const filteredConversations = useMemo(() => {
    const visibleItems = includeArchived
      ? conversations
      : conversations.filter((item) => item.status !== 'archived')
    const query = searchQuery.trim().toLowerCase()
    return query ? visibleItems.filter((item) => item.title.toLowerCase().includes(query)) : visibleItems
  }, [conversations, searchQuery, includeArchived])
  const selectedWorkspace = workspaceNavigation?.workspaces.find(
    (item) => item.projectWorkspaceId === workspaceNavigation.projectWorkspaceId,
  )
  const workspaceId = selectedWorkspace?.projectWorkspaceId
  const pending = workspaceNavigation?.pending === true

  const closeMenu = () => {
    beginClose()
    triggerRef.current?.focus()
  }

  const handleApplyRename = (conversationId: string) => {
    if (renameText.trim() && onRenameConversation) {
      onRenameConversation(conversationId, renameText.trim())
    }
    setRenamingId(null)
    searchRef.current?.focus()
  }

  const workspaceOption = (item: AgentWorkspaceProjection) => {
    const label = workspaceNavigation?.workspaces.some((other) => other !== item && other.title === item.title)
      ? item.directory
      : item.title
    return {
      value: item.projectWorkspaceId,
      label,
      render: (
        <span className="ai-v3-workspace-option">
          <V2Icon name="folder" size={14} aria-hidden="true" />
          <span className="gs-dd-value-text">{label}</span>
        </span>
      ),
    }
  }

  return (
    <div className="ai-v3-conversation-menu" ref={menuRef}>
      <button
        ref={triggerRef}
        type="button"
        className="ai-v3-conversation-trigger"
        onClick={() => {
          if (visible) closeMenu()
          else openMenu()
        }}
        title="切换或管理会话"
        aria-label={`当前会话：${activeConversation?.title || '新会话'}，切换或管理会话`}
        aria-haspopup="dialog"
        aria-expanded={visible}
        aria-controls={visible ? popoverId : undefined}
      >
        <span>{activeConversation?.title || '新会话'}</span>
        <span className={`asp-conv-chevron${visible ? ' is-open' : ''}`} aria-hidden="true">
          <ChevronDown size={14} strokeWidth={1.75} />
        </span>
      </button>

      {open && (
        <div
          id={popoverId}
          className={`ai-v3-conv-menu-popover${closing ? ' is-closing' : ''}`}
          role="dialog"
          aria-label="管理会话"
          style={availableHeight === undefined ? undefined : { maxHeight: availableHeight }}
          onAnimationEnd={(event) => {
            if (closing && event.target === event.currentTarget) finishClose()
          }}
        >
          <div className="ai-v3-conv-menu-scroll">
          {workspaceNavigation && (
            <section className="ai-v3-workspace-navigation">
              <div className="ai-v3-conversation-scope" role="group" aria-label="会话范围">
                <button
                  type="button"
                  className="ai-v3-scope-item"
                  aria-pressed={workspaceNavigation.view === 'document'}
                  disabled={pending}
                  onClick={() => workspaceNavigation.onSelect('document', workspaceId)}
                >
                  <V2Icon name="file-text" size={14} aria-hidden="true" />
                  当前文档
                </button>
                <button
                  type="button"
                  className="ai-v3-scope-item"
                  aria-pressed={workspaceNavigation.view === 'workspace'}
                  disabled={pending || workspaceNavigation.workspaces.length === 0}
                  onClick={() => workspaceNavigation.onSelect(
                    'workspace',
                    workspaceId ?? workspaceNavigation.workspaces[0]?.projectWorkspaceId,
                  )}
                >
                  <V2Icon name="folder" size={14} aria-hidden="true" />
                  整个工作区
                </button>
              </div>
              <div className="ai-v3-workspace-actions ai-v3-workspace-row">
                {workspaceNavigation.workspaces.length > 0 && (
                  <Dropdown
                    className="ai-v3-workspace-picker"
                    ariaLabel="选择工作区"
                    value={workspaceId ?? ''}
                    tip={selectedWorkspace?.directory}
                    disabled={pending}
                    onPick={(id) => {
                      if (id && id !== workspaceId) workspaceNavigation.onSelect('workspace', id)
                    }}
                    options={[
                      { value: '', label: '选择工作区', disabled: true },
                      ...workspaceNavigation.workspaces.map(workspaceOption),
                    ]}
                  />
                )}
                <button
                  type="button"
                  className={`as-v2-btn as-v2-btn--sm ai-v3-open-folder${workspaceNavigation.workspaces.length > 0 ? ' is-icon' : ''}`}
                  disabled={pending}
                  onClick={workspaceNavigation.onCreate}
                  title={tV3Panel(lang, 'openProjectFolder')}
                  aria-label={tV3Panel(lang, 'openProjectFolder')}
                >
                  <V2Icon name="folder-plus" size={15} aria-hidden="true" />
                  {workspaceNavigation.workspaces.length === 0 && tV3Panel(lang, 'openProjectFolder')}
                </button>
              </div>
              {selectedWorkspace && (
                <div className="ai-v3-workspace-group">
                  <WorkspaceBrief
                    key={JSON.stringify([workspaceId, selectedWorkspace.brief])}
                    folder={selectedWorkspace}
                    lang={lang}
                    pending={pending}
                    open={briefOpen}
                    onToggle={setBriefOpen}
                    onSave={workspaceNavigation.onSaveBrief}
                  />
                  {workspaceNavigation.onStyle && <WorkspaceWritingStyle key={selectedWorkspace.projectWorkspaceId}
                    folder={selectedWorkspace} lang={lang} apply={workspaceNavigation.onStyle} />}
                  {workspaceNavigation.view === 'workspace' && onWritingPrompt && (
                    <details className="ai-v3-workspace-facts">
                      <DisclosureSummary icon="task" label={tV3Panel(lang, 'writingTasks')} />
                      <div className="ai-v3-disclosure-body ai-v3-disclosure-options">
                        {(['interviewPrompt', 'outlinePrompt', 'argumentPrompt'] as const).map(key => (
                          <button type="button" className="ai-v3-disclosure-option" key={key} onClick={() => { closeMenu(); onWritingPrompt(tV3Panel(lang, key)) }}>
                            <V2Icon name="sparkles" size={14} aria-hidden="true" />
                            <span>{tV3Panel(lang, key)}</span>
                          </button>
                        ))}
                      </div>
                    </details>
                  )}
                  <WorkspaceReviews key={activeConversationId} items={selectedWorkspace.reviewItems ?? []} onReview={workspaceNavigation.onReview} lang={lang} />
                  {workspaceNavigation.view === 'workspace' && workspaceNavigation.onPickSourcePaths && (
                    <WorkspaceSourceSelection key={JSON.stringify([workspaceId, activeConversationId])}
                      folderId={selectedWorkspace.projectWorkspaceId} current={activeConversation?.sourceSelection?.paths ?? []}
                      navigation={workspaceNavigation} lang={lang} close={closeMenu} />
                  )}
                  {!!selectedWorkspace.pendingConversations?.length && workspaceNavigation.view === 'workspace' && (
                    <details className="ai-v3-workspace-facts">
                      <DisclosureSummary icon="history" label={tV3Panel(lang, 'pendingFolderConversations')}
                        count={selectedWorkspace.pendingConversations.length} />
                      <ul className="ai-v3-disclosure-body ai-v3-pending-list">
                        {selectedWorkspace.pendingConversations.map(conversation => (
                          <li key={conversation.conversationId}>
                            <div className="ai-v3-pending-title">{conversation.title}</div>
                            <small>{conversation.paths.join(' · ')}</small>
                            <div className="ai-v3-disclosure-actions">
                              <button type="button" className="as-v2-btn as-v2-btn--sm" disabled={pending || selectedWorkspace.unavailable}
                                onClick={() => workspaceNavigation.onClaimPendingConversation(selectedWorkspace.projectWorkspaceId, conversation.conversationId)}>
                                {tV3Panel(lang, 'claimFolderConversation')}
                              </button>
                            </div>
                          </li>
                        ))}
                      </ul>
                    </details>
                  )}
                  <WorkspaceFacts key={selectedWorkspace.projectWorkspaceId} folder={selectedWorkspace} navigation={workspaceNavigation} lang={lang} />
                  <div className="ai-v3-workspace-actions ai-v3-workspace-footer">
                    <button type="button" className="as-v2-btn as-v2-btn--sm is-ghost" disabled={pending} onClick={() => workspaceNavigation.onRelink(selectedWorkspace.projectWorkspaceId)}>
                      <V2Icon name="refresh" size={14} aria-hidden="true" />
                      重新关联目录
                    </button>
                    {workspaceNavigation.onAttachConversation && (
                      <button
                        type="button"
                        className="as-v2-btn as-v2-btn--sm is-ghost"
                        disabled={pending}
                        title={`将当前会话关联到 ${selectedWorkspace.title}`}
                        onClick={() => workspaceNavigation.onAttachConversation?.(selectedWorkspace.projectWorkspaceId)}
                      >
                        <V2Icon name="link" size={14} aria-hidden="true" />
                        关联当前会话
                      </button>
                    )}
                  </div>
                </div>
              )}
            </section>
          )}
          <section className="ai-v3-conv-section" aria-labelledby={`${popoverId}-conversations`}>
            <div className="ai-v3-conv-head">
              <span className="ai-v3-conv-heading" id={`${popoverId}-conversations`}>
                {tV3Panel(lang, 'conversationsHeading')}
              </span>
              <span className="ai-v3-disclosure-count">{filteredConversations.length}</span>
              <button
                type="button"
                className="as-v2-btn as-v2-btn--sm is-ghost ai-v3-conv-new"
                disabled={pending}
                onClick={() => {
                  onCreateConversation()
                  closeMenu()
                }}
                title="新建会话"
                data-testid="agent-conversation-new-in-menu"
              >
                <V2Icon name="plus" size={14} aria-hidden="true" />
                <span>新建</span>
              </button>
            </div>
            <div className="ai-v3-conv-search-box">
              <span className="ai-v3-conv-search-icon" aria-hidden="true">
                <V2Icon name="search" size={14} />
              </span>
              <input
                ref={searchRef}
                type="search"
                className="ai-v3-search-input"
                placeholder="搜索会话"
                aria-label="搜索会话"
                value={searchQuery}
                maxLength={200}
                onChange={(event) => {
                  setSearchQuery(event.target.value)
                  onSearch?.(event.target.value, includeArchived)
                }}
                autoFocus
              />
            </div>
            <label className="as-v2-check ai-v3-conv-archived-filter">
              <input
                type="checkbox"
                checked={includeArchived}
                onChange={(event) => {
                  setIncludeArchived(event.target.checked)
                  onSearch?.(searchQuery, event.target.checked)
                }}
              />
              <span className="as-v2-check-box" aria-hidden="true">
                <V2Icon name="check" size={11} />
              </span>
              包括归档会话
            </label>

            <ul className="ai-v3-conv-list">
              {filteredConversations.length === 0 ? (
                <li className="ai-v3-conv-empty">
                  <V2Icon name={searchQuery.trim() ? 'search' : 'comments'} size={20} aria-hidden="true" />
                  <span>{searchQuery.trim() ? '未找到会话' : '暂无会话'}</span>
                </li>
              ) : (
                filteredConversations.map((conversation) => {
                  const isActive = conversation.conversationId === activeConversationId
                  const isRenaming = renamingId === conversation.conversationId
                  const isDeleting = deletingId === conversation.conversationId
                  const isArchived = conversation.status === 'archived'
                  const archiveLabel = isArchived ? '取消归档' : '归档'

                  return (
                    <li
                      key={conversation.conversationId}
                      className={`ai-v3-conv-row${isActive ? ' active' : ''}${isRenaming ? ' is-editing' : ''}`}
                    >
                      {isRenaming ? (
                        <div className="ai-v3-conv-edit">
                          <input
                            type="text"
                            value={renameText}
                            aria-label="会话名称"
                            onChange={(event) => setRenameText(event.target.value)}
                            onKeyDown={(event) => {
                              if (event.key === 'Enter')
                                handleApplyRename(conversation.conversationId)
                              if (event.key === 'Escape') {
                                event.stopPropagation()
                                setRenamingId(null)
                                searchRef.current?.focus()
                              }
                            }}
                            autoFocus
                            className="ai-v3-search-input ai-v3-conv-rename-input"
                          />
                          <button
                            type="button"
                            className="ai-v3-icon-btn"
                            title="确认重命名"
                            aria-label="确认重命名"
                            onClick={() => handleApplyRename(conversation.conversationId)}
                          >
                            <V2Icon name="check" size={14} aria-hidden="true" />
                          </button>
                          <button
                            type="button"
                            className="ai-v3-icon-btn"
                            title="取消重命名"
                            aria-label="取消重命名"
                            onClick={() => {
                              setRenamingId(null)
                              searchRef.current?.focus()
                            }}
                          >
                            <V2Icon name="close" size={14} aria-hidden="true" />
                          </button>
                        </div>
                      ) : (
                        <>
                          <button
                            type="button"
                            className={`ai-v3-conv-item${isActive ? ' active' : ''}`}
                            aria-current={isActive ? 'true' : undefined}
                            disabled={pending}
                            onClick={() => {
                              if (!isDeleting) {
                                onSelectConversation(conversation.conversationId)
                                closeMenu()
                              }
                            }}
                          >
                            <span className="ai-v3-conv-item-info">
                              <span className="ai-v3-conv-item-title">{conversation.title}</span>
                              <span
                                className="ai-v3-conv-item-time"
                                title={conversation.updatedAt ? new Date(conversation.updatedAt).toLocaleString() : undefined}
                              >
                                {isArchived && <span className="ai-v3-conv-archived-tag">已归档</span>}
                                {conversation.updatedAt ? relativeTime(conversation.updatedAt, lang, now) : ''}
                              </span>
                            </span>
                          </button>
                          {isDeleting ? (
                            <div className="ai-v3-conv-delete-confirm">
                              <span>确认删除？</span>
                              <button
                                type="button"
                                className="as-v2-btn as-v2-btn--sm is-danger ai-v3-conv-delete"
                                autoFocus
                                onClick={() => {
                                  onDeleteConversation?.(conversation.conversationId)
                                  setDeletingId(null)
                                  searchRef.current?.focus()
                                }}
                              >
                                删除
                              </button>
                              <button
                                type="button"
                                className="as-v2-btn as-v2-btn--sm is-ghost"
                                onClick={() => {
                                  setDeletingId(null)
                                  searchRef.current?.focus()
                                }}
                              >
                                取消
                              </button>
                            </div>
                          ) : (
                            <div className="ai-v3-conv-item-actions">
                              {onRenameConversation && (
                                <button
                                  type="button"
                                  className="ai-v3-icon-btn"
                                  title="重命名"
                                  aria-label={`重命名会话：${conversation.title}`}
                                  onClick={() => {
                                    setRenamingId(conversation.conversationId)
                                    setRenameText(conversation.title)
                                  }}
                                >
                                  <V2Icon name="rename" size={14} aria-hidden="true" />
                                </button>
                              )}
                              {onArchiveConversation && (
                                <button
                                  type="button"
                                  className="ai-v3-icon-btn"
                                  title={archiveLabel}
                                  aria-label={`${archiveLabel}会话：${conversation.title}`}
                                  onClick={() => {
                                    onArchiveConversation(conversation.conversationId, !isArchived)
                                    if (!isArchived && !includeArchived) {
                                      searchRef.current?.focus()
                                    }
                                  }}
                                >
                                  <V2Icon name={isArchived ? 'restore' : 'archive'} size={14} aria-hidden="true" />
                                </button>
                              )}
                              {onExportConversation && (
                                <button
                                  type="button"
                                  className="ai-v3-icon-btn"
                                  title="导出为 Markdown"
                                  aria-label={`导出会话为 Markdown：${conversation.title}`}
                                  onClick={() =>
                                    onExportConversation(conversation.conversationId, 'markdown')
                                  }
                                >
                                  <V2Icon name="download" size={14} aria-hidden="true" />
                                </button>
                              )}
                              {onDeleteConversation && conversations.length > 1 && (
                                <button
                                  type="button"
                                  className="ai-v3-icon-btn is-danger"
                                  title="删除会话"
                                  aria-label={`删除会话：${conversation.title}`}
                                  onClick={() => setDeletingId(conversation.conversationId)}
                                >
                                  <V2Icon name="trash" size={14} aria-hidden="true" />
                                </button>
                              )}
                            </div>
                          )}
                        </>
                      )}
                    </li>
                  )
                })
              )}
            </ul>
          </section>
          </div>
        </div>
      )}
    </div>
  )
}
