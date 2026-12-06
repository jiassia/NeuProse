import React, { useState, useMemo, useRef, useEffect, useId } from 'react'
import { Archive, Check, ChevronDown, Download, Pencil, Plus, Trash2, X } from 'lucide-react'
import type { ConversationRecord, WorkspaceNavigation } from './types'
import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'
import { WorkspaceSourceSelection } from './WorkspaceSourceSelection'
import { WorkspaceFacts } from './WorkspaceFacts'
import { WorkspaceWritingStyle } from './WorkspaceWritingStyle'
import { WorkspaceReviews } from './WorkspaceReviews'
import { Dropdown } from '../dropdown'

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
  const [searchQuery, setSearchQuery] = useState('')
  const [includeArchived, setIncludeArchived] = useState(false)
  const [renamingId, setRenamingId] = useState<string | null>(null)
  const [renameText, setRenameText] = useState('')
  const [deletingId, setDeletingId] = useState<string | null>(null)
  const [availableHeight, setAvailableHeight] = useState<number | undefined>()
  const menuRef = useRef<HTMLDivElement | null>(null)
  const triggerRef = useRef<HTMLButtonElement | null>(null)
  const searchRef = useRef<HTMLInputElement | null>(null)
  const popoverId = useId()

  useEffect(() => {
    if (!open) return

    const handleClickOutside = (event: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(event.target as Node)) {
        setOpen(false)
        setRenamingId(null)
        setDeletingId(null)
      }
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
      setOpen(false)
      triggerRef.current?.focus()
    }
    window.addEventListener('mousedown', handleClickOutside)
    window.addEventListener('keydown', handleKeyDown)
    return () => {
      window.removeEventListener('mousedown', handleClickOutside)
      window.removeEventListener('keydown', handleKeyDown)
    }
  }, [open, deletingId, renamingId])

  useEffect(() => {
    if (!open) return
    const panel = menuRef.current?.closest<HTMLElement>('.ai-v3-panel')
    const header = menuRef.current?.closest<HTMLElement>('.ai-v3-header')
    if (!panel || !header) return

    const updateAvailableHeight = () => {
      const panelRect = panel.getBoundingClientRect()
      const headerRect = header.getBoundingClientRect()
      if (panelRect.height > 0 && headerRect.height > 0) {
        setAvailableHeight(Math.min(440, Math.max(0, panelRect.bottom - headerRect.bottom - 14)))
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
    const visible = includeArchived
      ? conversations
      : conversations.filter((item) => item.status !== 'archived')
    const query = searchQuery.trim().toLowerCase()
    return query ? visible.filter((item) => item.title.toLowerCase().includes(query)) : visible
  }, [conversations, searchQuery, includeArchived])
  const selectedWorkspace = workspaceNavigation?.workspaces.find(
    (item) => item.projectWorkspaceId === workspaceNavigation.projectWorkspaceId,
  )
  const workspaceId = selectedWorkspace?.projectWorkspaceId
  const pending = workspaceNavigation?.pending === true

  const closeMenu = () => {
    setOpen(false)
    setRenamingId(null)
    setDeletingId(null)
    triggerRef.current?.focus()
  }

  const handleApplyRename = (conversationId: string) => {
    if (renameText.trim() && onRenameConversation) {
      onRenameConversation(conversationId, renameText.trim())
    }
    setRenamingId(null)
    searchRef.current?.focus()
  }

  return (
    <div className="ai-v3-conversation-menu" ref={menuRef}>
      <button
        ref={triggerRef}
        type="button"
        className="ai-v3-conversation-trigger"
        onClick={() => {
          if (open) closeMenu()
          else setOpen(true)
        }}
        title="切换或管理会话"
        aria-label={`当前会话：${activeConversation?.title || '新会话'}，切换或管理会话`}
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-controls={open ? popoverId : undefined}
      >
        <span>{activeConversation?.title || '新会话'}</span>
        <span className={`asp-conv-chevron${open ? ' is-open' : ''}`} aria-hidden="true">
          <ChevronDown size={14} strokeWidth={1.75} />
        </span>
      </button>

      {open && (
        <div
          id={popoverId}
          className="ai-v3-conv-menu-popover"
          role="dialog"
          aria-label="管理会话"
          style={availableHeight === undefined ? undefined : { maxHeight: availableHeight }}
        >
          {workspaceNavigation && (
            <div className="ai-v3-workspace-navigation">
              <div className="ai-v3-conversation-scope" role="group" aria-label="会话范围">
                <button
                  type="button"
                  aria-pressed={workspaceNavigation.view === 'document'}
                  disabled={pending}
                  onClick={() => workspaceNavigation.onSelect('document', workspaceId)}
                >
                  当前文档
                </button>
                <button
                  type="button"
                  aria-pressed={workspaceNavigation.view === 'workspace'}
                  disabled={pending || workspaceNavigation.workspaces.length === 0}
                  onClick={() => workspaceNavigation.onSelect(
                    'workspace',
                    workspaceId ?? workspaceNavigation.workspaces[0]?.projectWorkspaceId,
                  )}
                >
                  整个工作区
                </button>
              </div>
              <div className="ai-v3-workspace-actions">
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
                      ...workspaceNavigation.workspaces.map((item) => ({
                        value: item.projectWorkspaceId,
                        label: workspaceNavigation.workspaces.some(other => other !== item && other.title === item.title) ? item.directory : item.title,
                      })),
                    ]}
                  />
                )}
                <button type="button" disabled={pending} onClick={workspaceNavigation.onCreate}>
                  {tV3Panel(lang, 'openProjectFolder')}
                </button>
              </div>
              {selectedWorkspace && (
                <form key={JSON.stringify([workspaceId, selectedWorkspace.brief])} onSubmit={event => {
                  event.preventDefault()
                  const brief = new FormData(event.currentTarget).get('brief')
                  if (typeof brief === 'string') workspaceNavigation.onSaveBrief?.(selectedWorkspace.projectWorkspaceId, brief, selectedWorkspace.brief ?? '')
                }}>
                  <label>{tV3Panel(lang, 'folderBrief')}
                    <textarea name="brief" rows={2} maxLength={6000} defaultValue={selectedWorkspace.brief ?? ''} />
                  </label>
                  <button type="submit" disabled={pending}>{tV3Panel(lang, 'saveFolderBrief')}</button>
                </form>
              )}
              {selectedWorkspace && workspaceNavigation.onStyle && <WorkspaceWritingStyle key={selectedWorkspace.projectWorkspaceId}
                folder={selectedWorkspace} lang={lang} apply={workspaceNavigation.onStyle} />}
              {selectedWorkspace && workspaceNavigation.view === 'workspace' && onWritingPrompt && (
                <details className="ai-v3-workspace-facts"><summary>{tV3Panel(lang, 'writingTasks')}</summary>
                  {(['interviewPrompt', 'outlinePrompt', 'argumentPrompt'] as const).map(key => (
                    <button type="button" key={key} onClick={() => { closeMenu(); onWritingPrompt(tV3Panel(lang, key)) }}>
                      {tV3Panel(lang, key)}
                    </button>
                  ))}
                </details>
              )}
              {selectedWorkspace && (
                <WorkspaceReviews key={activeConversationId} items={selectedWorkspace.reviewItems ?? []} onReview={workspaceNavigation.onReview} lang={lang} />
              )}
              {selectedWorkspace && workspaceNavigation.view === 'workspace' && workspaceNavigation.onPickSourcePaths && (
                <WorkspaceSourceSelection key={JSON.stringify([workspaceId, activeConversationId])}
                  folderId={selectedWorkspace.projectWorkspaceId} current={activeConversation?.sourceSelection?.paths ?? []}
                  navigation={workspaceNavigation} lang={lang} close={closeMenu} />
              )}
              {!!selectedWorkspace?.pendingConversations?.length && workspaceNavigation.view === 'workspace' && (
                <details className="ai-v3-workspace-facts">
                  <summary>{tV3Panel(lang, 'pendingFolderConversations')} ({selectedWorkspace.pendingConversations.length})</summary>
                  <ul>
                    {selectedWorkspace.pendingConversations.map(conversation => (
                      <li key={conversation.conversationId}>
                        <div>{conversation.title}</div>
                        <small>{conversation.paths.join(' · ')}</small>
                        <div className="ai-v3-workspace-actions">
                          <button type="button" disabled={pending || selectedWorkspace.unavailable}
                            onClick={() => workspaceNavigation.onClaimPendingConversation(selectedWorkspace.projectWorkspaceId, conversation.conversationId)}>
                            {tV3Panel(lang, 'claimFolderConversation')}
                          </button>
                        </div>
                      </li>
                    ))}
                  </ul>
                </details>
              )}
              {selectedWorkspace && (
                <WorkspaceFacts key={selectedWorkspace.projectWorkspaceId} folder={selectedWorkspace} navigation={workspaceNavigation} lang={lang} />
              )}
              {selectedWorkspace && (
                <div className="ai-v3-workspace-actions">
                  <button type="button" disabled={pending} onClick={() => workspaceNavigation.onRelink(selectedWorkspace.projectWorkspaceId)}>
                    重新关联目录
                  </button>
                  {workspaceNavigation.onAttachConversation && (
                    <button
                      type="button"
                      disabled={pending}
                      title={`将当前会话关联到 ${selectedWorkspace.title}`}
                      onClick={() => workspaceNavigation.onAttachConversation?.(selectedWorkspace.projectWorkspaceId)}
                    >
                      关联当前会话
                    </button>
                  )}
                </div>
              )}
            </div>
          )}
          <div className="ai-v3-conv-search-box">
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
            <button
              type="button"
              className="ai-v3-icon-btn ai-v3-conv-new"
              disabled={pending}
              onClick={() => {
                onCreateConversation()
                closeMenu()
              }}
              title="新建会话"
              data-testid="agent-conversation-new-in-menu"
            >
              <Plus size={14} strokeWidth={1.75} aria-hidden />
              <span>新建</span>
            </button>
          </div>
          <label className="ai-v3-conv-archived-filter">
            <input
              type="checkbox"
              checked={includeArchived}
              onChange={(event) => {
                setIncludeArchived(event.target.checked)
                onSearch?.(searchQuery, event.target.checked)
              }}
            />
            包括归档会话
          </label>

          <ul className="ai-v3-conv-list">
            {filteredConversations.length === 0 ? (
              <li className="ai-v3-conv-empty">{searchQuery.trim() ? '未找到会话' : '暂无会话'}</li>
            ) : (
              filteredConversations.map((conversation) => {
                const isActive = conversation.conversationId === activeConversationId
                const isRenaming = renamingId === conversation.conversationId
                const isDeleting = deletingId === conversation.conversationId
                const archiveLabel = conversation.status === 'archived' ? '取消归档' : '归档'

                return (
                  <li
                    key={conversation.conversationId}
                    className={`ai-v3-conv-row${isActive ? ' active' : ''}`}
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
                          className="ai-v3-search-input"
                        />
                        <button
                          type="button"
                          className="ai-v3-icon-btn"
                          title="确认重命名"
                          aria-label="确认重命名"
                          onClick={() => handleApplyRename(conversation.conversationId)}
                        >
                          <Check size={15} strokeWidth={1.75} aria-hidden />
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
                          <X size={15} strokeWidth={1.75} aria-hidden />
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
                            <span className="ai-v3-conv-item-time">
                              {conversation.status === 'archived' ? '已归档 ' : ''}
                              {conversation.updatedAt
                                ? new Date(conversation.updatedAt).toLocaleTimeString()
                                : ''}
                            </span>
                          </span>
                          {isActive && <Check size={14} strokeWidth={1.75} aria-hidden />}
                        </button>
                        {isDeleting ? (
                          <div className="ai-v3-conv-delete-confirm">
                            <span>确认删除？</span>
                            <button
                              type="button"
                              className="ai-v3-icon-btn ai-v3-conv-delete"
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
                              className="ai-v3-icon-btn"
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
                                <Pencil size={14} strokeWidth={1.75} aria-hidden />
                              </button>
                            )}
                            {onArchiveConversation && (
                              <button
                                type="button"
                                className="ai-v3-icon-btn"
                                title={archiveLabel}
                                aria-label={`${archiveLabel}会话：${conversation.title}`}
                                onClick={() => {
                                  onArchiveConversation(
                                    conversation.conversationId,
                                    conversation.status !== 'archived',
                                  )
                                  if (conversation.status !== 'archived' && !includeArchived) {
                                    searchRef.current?.focus()
                                  }
                                }}
                              >
                                <Archive size={14} strokeWidth={1.75} aria-hidden />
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
                                <Download size={14} strokeWidth={1.75} aria-hidden />
                              </button>
                            )}
                            {onDeleteConversation && conversations.length > 1 && (
                              <button
                                type="button"
                                className="ai-v3-icon-btn"
                                title="删除会话"
                                aria-label={`删除会话：${conversation.title}`}
                                onClick={() => setDeletingId(conversation.conversationId)}
                              >
                                <Trash2 size={14} strokeWidth={1.75} aria-hidden />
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
        </div>
      )}
    </div>
  )
}
