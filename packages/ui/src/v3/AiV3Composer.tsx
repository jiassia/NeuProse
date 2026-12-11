import React, { useCallback, useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { Check, ChevronDown, Shield, ShieldAlert, ShieldCheck } from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import { PanelIcon } from './panel-icons'
import { AiV3ToolPalette } from './AiV3ToolPalette'
import { usePromptPrediction } from '../inline-completion'
import { tV3Panel } from './i18n/strings-panel'
import type { AiV3PanelProps, DocumentKind, QuotedMessageItem } from './types'

export interface AiV3ComposerProps {
  readonly fileRail?: React.ReactNode

  readonly prompt: string

  readonly onPromptChange: (val: string) => void

  readonly onSend: AiV3PanelProps['onSend']

  readonly onStop?: (() => void) | undefined

  readonly busy: boolean
  readonly disabled?: boolean | undefined
  readonly editTarget?: AiV3PanelProps['editTarget']
  readonly activeEditTarget?: AiV3PanelProps['activeEditTarget']
  /** Shown instead of the "no edit target" line while a folder conversation has no explicit target. */
  readonly workspaceScopeLabel?: string | undefined

  readonly scopeQuote?: AiV3PanelProps['scopeQuote']

  readonly quotedMessage?: QuotedMessageItem | undefined
  readonly onDismissQuotedMessage?: (() => void) | undefined

  readonly attachments?:
    | readonly {
        readonly name: string
        readonly size?: number | undefined
        readonly ext?: string | undefined
        readonly path?: string | undefined
      }[]
    | undefined
  readonly onPickAttachments?: (() => void) | undefined
  readonly onPickDirectory?: (() => void) | undefined
  readonly onRemoveAttachment?: ((index: number) => void) | undefined

  readonly attachedSkills?: readonly { readonly id: string; readonly name: string }[] | undefined
  readonly onRemoveSkill?: ((id: string) => void) | undefined
  readonly onOpenSkillsModal?: (() => void) | undefined
  readonly renderModelPicker?: (() => React.ReactNode) | undefined

  readonly onListTools?: AiV3PanelProps['onListTools']
  readonly documentKind?: DocumentKind | 'workspace' | undefined
  readonly onOpenExtensions?: (() => void) | undefined
  readonly lang?: Lang | undefined
  readonly commandMode?: 'ask' | 'auto' | 'full' | undefined
  readonly onChangeCommandMode?: ((mode: 'ask' | 'auto' | 'full') => void) | undefined
  /** Conversation scope for prompt prediction; switching it drops any pending suggestion. */
  readonly promptScopeKey?: string | undefined
}

const MAX_INPUT_HEIGHT = 156

function Chip({
  icon,
  label,
  className = '',
  onRemove,
  removeLabel,
}: {
  readonly icon: 'paperclip' | 'sparkles'
  readonly label: string
  readonly className?: string
  readonly onRemove?: (() => void) | undefined
  readonly removeLabel: string
}) {
  return (
    <span className={`ai-v3-ref-chip asp-chip ${className}`}>
      <PanelIcon name={icon} size={13} />
      <span className="asp-chip-label" title={label}>
        {label}
      </span>
      {onRemove && (
        <button type="button" className="ai-v3-ref-chip-remove asp-chip-remove" onClick={onRemove} aria-label={removeLabel}>
          <PanelIcon name="xmark" size={11} />
        </button>
      )}
    </span>
  )
}

function QuoteCard({
  label,
  children,
  onDismiss,
  dismissLabel,
}: {
  readonly label: string
  readonly children?: React.ReactNode
  readonly onDismiss?: (() => void) | undefined
  readonly dismissLabel: string
}) {
  return (
    <section className="ai-v3-composer-quote asp-quote" aria-label={label}>
      <div className="asp-quote-head">
        <PanelIcon name="quote" size={13} />
        <span className="asp-quote-label" title={label}>
          {label}
        </span>
        {onDismiss && (
          <button type="button" className="ai-v3-composer-quote-remove asp-chip-remove" onClick={onDismiss} aria-label={dismissLabel} data-tip={dismissLabel}>
            <PanelIcon name="xmark" size={11} />
          </button>
        )}
      </div>
      {children}
    </section>
  )
}

function AddMenu({
  onPickAttachments,
  onPickDirectory,
  onOpenSkillsModal,
  onOpenTools,
}: {
  readonly onPickAttachments?: (() => void) | undefined
  readonly onPickDirectory?: (() => void) | undefined
  readonly onOpenSkillsModal?: (() => void) | undefined
  readonly onOpenTools?: (() => void) | undefined
}) {
  const [open, setOpen] = useState(false)
  const [menuStyle, setMenuStyle] = useState<React.CSSProperties>({})
  const rootRef = useRef<HTMLDivElement>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)
  const menuRef = useRef<HTMLDivElement>(null)

  const updateMenuPosition = useCallback(() => {
    const rect = triggerRef.current?.getBoundingClientRect()
    if (!rect) return
    const left = Math.max(8, Math.min(rect.left, window.innerWidth - 248))
    const bottom = Math.max(8, window.innerHeight - rect.top + 8)
    setMenuStyle({ left, bottom })
  }, [])

  useEffect(() => {
    if (!open) return
    updateMenuPosition()
    const dismiss = (event: PointerEvent) => {
      const target = event.target as Node
      if (!rootRef.current?.contains(target) && !menuRef.current?.contains(target)) {
        setOpen(false)
      }
    }
    const key = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        setOpen(false)
        triggerRef.current?.focus()
      }
    }
    document.addEventListener('pointerdown', dismiss)
    document.addEventListener('keydown', key)
    window.addEventListener('resize', updateMenuPosition)
    return () => {
      document.removeEventListener('pointerdown', dismiss)
      document.removeEventListener('keydown', key)
      window.removeEventListener('resize', updateMenuPosition)
    }
  }, [open, updateMenuPosition])
  const items = [
    onOpenTools && { icon: 'terminal' as const, label: '快捷工具…', run: onOpenTools, testId: 'agent-add-tools' },
    onPickAttachments && { icon: 'paperclip' as const, label: '添加文件…', run: onPickAttachments, testId: 'agent-add-attachment' },
    onPickDirectory && { icon: 'folder' as const, label: '添加文件夹…', run: onPickDirectory, testId: 'agent-add-folder' },
    onOpenSkillsModal && { icon: 'sparkles' as const, label: '使用技能…', run: onOpenSkillsModal, testId: 'agent-add-skill' },
  ].filter(Boolean) as { icon: 'paperclip' | 'folder' | 'sparkles' | 'terminal'; label: string; run: () => void; testId: string }[]
  if (!items.length) return null
  return (
    <div className="asp-menu-anchor" ref={rootRef}>
      <button
        ref={triggerRef}
        type="button"
        className="asp-tool-btn"
        aria-label="添加"
        title="快捷工具、文件、文件夹或技能"
        aria-haspopup="menu"
        aria-expanded={open}
        data-testid="agent-add-menu"
        onClick={() => {
          if (!open) updateMenuPosition()
          setOpen((v) => !v)
        }}
        onKeyDown={(event) => {
          if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
            event.preventDefault()
            updateMenuPosition()
            setOpen(true)
            requestAnimationFrame(() => {
              const menuButtons = Array.from(
                menuRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]') ?? [],
              )
              const target = event.key === 'ArrowUp' ? menuButtons[menuButtons.length - 1] : menuButtons[0]
              target?.focus()
            })
          }
        }}
      >
        <PanelIcon name="plus" size={16} />
      </button>
      {open &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={menuRef}
            className="asp-menu asp-menu-up asp-menu-portal"
            role="menu"
            aria-label="添加"
            style={menuStyle}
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
                event.currentTarget.querySelectorAll<HTMLButtonElement>('[role="menuitem"]'),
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
            {items.map((item) => (
              <button
                key={item.label}
                type="button"
                role="menuitem"
                className="asp-menu-item"
                data-testid={item.testId}
                onClick={() => {
                  setOpen(false)
                  item.run()
                }}
              >
                <PanelIcon name={item.icon} size={15} />
                <span>{item.label}</span>
              </button>
            ))}
          </div>,
          document.body,
        )}
    </div>
  )
}

function CommandModeDropdown({
  mode,
  lang,
  onChange,
}: {
  readonly mode: 'ask' | 'auto' | 'full'
  readonly lang: Lang
  readonly onChange?: ((next: 'ask' | 'auto' | 'full') => void) | undefined
}) {
  const [open, setOpen] = useState(false)
  const rootRef = useRef<HTMLDivElement>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)
  const isZh = lang === 'zh' || lang === 'zh-TW'

  useEffect(() => {
    if (!open) return
    const dismiss = (event: PointerEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) setOpen(false)
    }
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        setOpen(false)
        triggerRef.current?.focus()
      }
    }
    document.addEventListener('pointerdown', dismiss)
    document.addEventListener('keydown', onKey)
    return () => {
      document.removeEventListener('pointerdown', dismiss)
      document.removeEventListener('keydown', onKey)
    }
  }, [open])

  const options: ReadonlyArray<{
    readonly value: 'ask' | 'auto' | 'full'
    readonly label: string
    readonly desc: string
  }> = [
    {
      value: 'ask',
      label: tV3Panel(lang, 'commandModeAsk'),
      desc: isZh ? '执行命令前先确认，在沙箱内运行' : 'Confirm before running commands (sandboxed)',
    },
    {
      value: 'auto',
      label: tV3Panel(lang, 'commandModeAuto'),
      desc: isZh ? '沙箱内自动运行，省心安全（推荐）' : 'Run commands automatically in sandbox',
    },
    {
      value: 'full',
      label: tV3Panel(lang, 'commandModeFull'),
      desc: isZh ? '不受沙箱限制，仅用于可信任务' : 'Unrestricted access — trusted tasks only',
    },
  ]

  const currentLabel =
    mode === 'full'
      ? tV3Panel(lang, 'commandModeFull')
      : mode === 'ask'
        ? tV3Panel(lang, 'commandModeAsk')
        : tV3Panel(lang, 'commandModeAuto')

  const currentTip = tV3Panel(
    lang,
    mode === 'full' ? 'commandModeTipFull' : mode === 'ask' ? 'commandModeTipAsk' : 'commandModeTipAuto',
  )

  const interactive = Boolean(onChange)
  const modeMenuTitle = isZh ? '执行审批模式' : 'Execution approval'
  const modeAriaLabel = isZh ? `${modeMenuTitle}：${currentLabel}` : `${modeMenuTitle}: ${currentLabel}`

  const renderModeIcon = (value: 'ask' | 'auto' | 'full', size = 13) => {
    if (value === 'full') return <ShieldAlert size={size} strokeWidth={1.75} aria-hidden="true" />
    if (value === 'ask') return <Shield size={size} strokeWidth={1.75} aria-hidden="true" />
    return <ShieldCheck size={size} strokeWidth={1.75} aria-hidden="true" />
  }

  return (
    <div
      className="asp-mode-anchor"
      ref={rootRef}
      onBlur={(event) => {

        if (open && !rootRef.current?.contains(event.relatedTarget as Node | null)) {
          setOpen(false)
        }
      }}
    >
      <button
        ref={triggerRef}
        type="button"
        disabled={!interactive}
        className={`asp-command-mode is-${mode}${open ? ' is-open' : ''}`}
        data-testid="agent-command-mode"
        data-command-mode={mode}
        title={currentTip}
        aria-label={modeAriaLabel}
        aria-haspopup={interactive ? 'menu' : undefined}
        aria-expanded={interactive ? open : undefined}
        onClick={() => {
          if (interactive) setOpen((v) => !v)
        }}
        onKeyDown={(event) => {
          if (!interactive) return
          if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
            event.preventDefault()
            setOpen(true)
            requestAnimationFrame(() => {
              const items = Array.from(
                rootRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitemradio"]') ?? [],
              )
              const target = event.key === 'ArrowUp' ? items[items.length - 1] : items[0]
              target?.focus()
            })
          }
        }}
      >
        {renderModeIcon(mode, 13)}
        <span>{currentLabel}</span>
        {interactive && (
          <ChevronDown
            size={12}
            strokeWidth={1.75}
            aria-hidden="true"
            className={`asp-mode-chevron${open ? ' is-open' : ''}`}
          />
        )}
      </button>
      {interactive && open && (
        <div
          className="asp-menu asp-menu-up asp-mode-menu"
          role="menu"
          aria-label={isZh ? '选择命令审批方式' : 'Select command approval mode'}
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
              event.currentTarget.querySelectorAll<HTMLButtonElement>('[role="menuitemradio"]'),
            )
            if (!buttons.length) return
            const current = buttons.indexOf(document.activeElement as HTMLButtonElement)
            const next =
              event.key === 'Home'
                ? 0
                : event.key === 'End'
                  ? buttons.length - 1
                  : (current + (event.key === 'ArrowDown' ? 1 : -1) + buttons.length) % buttons.length
            buttons[next]?.focus()
          }}
        >
          <div className="asp-menu-label">{modeMenuTitle}</div>
          {options.map((opt) => {
            const active = opt.value === mode
            return (
              <button
                key={opt.value}
                type="button"
                role="menuitemradio"
                tabIndex={-1}
                aria-checked={active}
                className={`asp-menu-item asp-mode-option is-${opt.value}${active ? ' is-active' : ''}`}
                data-testid={`agent-command-mode-option-${opt.value}`}
                onClick={() => {
                  setOpen(false)
                  if (opt.value !== mode) onChange?.(opt.value)
                  triggerRef.current?.focus()
                }}
              >
                <span className={`asp-mode-option-icon is-${opt.value}`}>
                  {renderModeIcon(opt.value, 15)}
                </span>
                <span className="asp-mode-option-text">
                  <span className="asp-mode-option-title">{opt.label}</span>
                  <span className="asp-mode-option-desc">{opt.desc}</span>
                </span>
                {active && (
                  <Check size={14} strokeWidth={2} className="asp-mode-option-check" aria-hidden="true" />
                )}
              </button>
            )
          })}
        </div>
      )}
    </div>
  )
}

export function AiV3Composer({
  prompt,
  onPromptChange,
  onSend,
  onStop,
  busy,
  disabled = false,
  editTarget,
  activeEditTarget,
  workspaceScopeLabel,
  scopeQuote,
  quotedMessage,
  onDismissQuotedMessage,
  attachments = [],
  fileRail,
  onPickAttachments,
  onPickDirectory,
  onRemoveAttachment,
  attachedSkills = [],
  onRemoveSkill,
  onOpenSkillsModal,
  renderModelPicker,
  onListTools,
  documentKind = 'workspace',
  onOpenExtensions,
  lang = 'zh',
  commandMode,
  onChangeCommandMode,
  promptScopeKey,
}: AiV3ComposerProps): React.JSX.Element {
  const textareaRef = useRef<HTMLTextAreaElement | null>(null)
  const [palette, setPalette] = useState<{ query: string } | null>(null)
  const openPalette = onListTools ? (query = '') => setPalette({ query }) : undefined
  usePromptPrediction({
    ref: textareaRef,
    blocked: busy || disabled || palette !== null,
    scopeKey: `agent:${promptScopeKey ?? ''}`,
  })

  useEffect(() => {
    const el = textareaRef.current
    if (!el) return
    el.style.height = 'auto'
    el.style.height = `${Math.min(el.scrollHeight, MAX_INPUT_HEIGHT)}px`
  }, [prompt])

  const canSend = !disabled && Boolean(prompt.trim())
  // The task model (writing vs long-form planning) is matched automatically per run in useAgentRuntime.send.
  const submit = (text: string) => onSend(text)
  const send = () => {
    if (canSend) submit(prompt.trim())
  }
  const focusInput = () => textareaRef.current?.focus()

  return (
    <div className="ai-v3-composer asp-composer">
      {palette && onListTools && (
        <AiV3ToolPalette
          documentKind={documentKind}
          loadTools={onListTools}
          initialQuery={palette.query}
          onInvoke={submit}
          onCreateTool={
            onOpenExtensions
              ? () => {
                  setPalette(null)
                  onOpenExtensions()
                }
              : undefined
          }
          onClose={(restoreQuery) => {
            setPalette(null)
            if (restoreQuery !== undefined && !prompt) onPromptChange(`/${restoreQuery}`)
            requestAnimationFrame(() => focusInput())
          }}
        />
      )}
      {editTarget !== undefined && (
        <div
          className={`ai-v3-composer-target${!editTarget && workspaceScopeLabel ? ' is-workspace-scope' : ''}`}
          aria-live="polite"
        >
          <span title={editTarget?.title ?? workspaceScopeLabel}>
            {editTarget
              ? `本轮编辑：${editTarget.title}`
              : (workspaceScopeLabel ?? '未选定编辑目标')}
          </span>
          {activeEditTarget && activeEditTarget.documentId !== editTarget?.documentId && (
            <span title={activeEditTarget.title}>运行中的编辑目标：{activeEditTarget.title}</span>
          )}
        </div>
      )}
      <div className="ai-v3-composer-shell asp-composer-card">
        {scopeQuote && (
          <QuoteCard
            label={scopeQuote.label}
            dismissLabel="清除选区引用"
            onDismiss={
              scopeQuote.onDismiss
                ? () => {
                    scopeQuote.onDismiss?.()
                    focusInput()
                  }
                : undefined
            }
          >
            {scopeQuote.preview != null ? (
              <div className="ai-v3-composer-quote-preview asp-quote-body" role="region" aria-label="引用内容预览" tabIndex={0}>
                {scopeQuote.preview}
              </div>
            ) : scopeQuote.excerpt ? (
              <div className="ai-v3-composer-quote-excerpt asp-quote-body" role="region" aria-label="引用内容" tabIndex={0}>
                {scopeQuote.excerpt}
              </div>
            ) : null}
          </QuoteCard>
        )}

        {quotedMessage && (
          <QuoteCard
            label={`引用 · ${quotedMessage.label}`}
            dismissLabel="清除消息引用"
            onDismiss={
              onDismissQuotedMessage
                ? () => {
                    onDismissQuotedMessage()
                    focusInput()
                  }
                : undefined
            }
          >
            <div className="ai-v3-composer-quote-excerpt asp-quote-body" role="region" aria-label="引用消息内容" tabIndex={0}>
              {quotedMessage.excerpt}
            </div>
          </QuoteCard>
        )}

        {(attachments.length > 0 || attachedSkills.length > 0) && (
          <div className="ai-v3-attached-chips asp-chips">
            {attachments.map((att, idx) => (
              <Chip
                key={`att-${idx}`}
                icon="paperclip"
                label={att.name}
                removeLabel={`移除附件 ${att.name}`}
                onRemove={onRemoveAttachment ? () => onRemoveAttachment(idx) : undefined}
              />
            ))}
            {attachedSkills.map((sk) => (
              <Chip
                key={`sk-${sk.id}`}
                icon="sparkles"
                label={sk.name}
                className="ai-v3-skill-chip is-skill"
                removeLabel={`移除技能 ${sk.name}`}
                onRemove={onRemoveSkill ? () => onRemoveSkill(sk.id) : undefined}
              />
            ))}
          </div>
        )}

        <textarea
          ref={textareaRef}
          className="ai-v3-textarea asp-input"
          aria-label="输入指令"
          placeholder={busy ? '补充要求，Agent 会在当前任务中采纳' : '描述你想完成的工作'}
          value={prompt}
          onChange={(e) => {

            if (openPalette && !prompt && e.target.value === '/') {
              openPalette()
              return
            }
            onPromptChange(e.target.value)
          }}
          onKeyDown={(e) => {
            // Alt+Enter may be the suggestion accept key; an accepted suggestion is already defaultPrevented.
            if (e.key === 'Enter' && !e.shiftKey && !e.altKey && !e.defaultPrevented && !e.nativeEvent.isComposing) {
              e.preventDefault()
              send()
            }
          }}
          rows={1}
        />

        {fileRail}
        <div className="ai-v3-composer-toolbar asp-composer-bar">
          <div className="asp-composer-leading">
            <AddMenu
              onPickAttachments={onPickAttachments}
              onPickDirectory={onPickDirectory}
              onOpenSkillsModal={onOpenSkillsModal}
              onOpenTools={openPalette}
            />
            {renderModelPicker && <div className="asp-model-slot">{renderModelPicker()}</div>}
          </div>
          <div className="asp-composer-trailing">
            {commandMode && (
              <CommandModeDropdown
                mode={commandMode}
                lang={lang}
                onChange={onChangeCommandMode}
              />
            )}
            {busy && onStop && (
              <button
                type="button"
                className="ai-v3-send-stop-btn stop asp-round-btn is-stop"
                onClick={onStop}
                title="停止任务"
                aria-label="停止任务"
                data-testid="agent-stop"
              >
                <PanelIcon name="stop" size={14} />
              </button>
            )}
            <button
              type="button"
              className="ai-v3-send-stop-btn send asp-round-btn is-send"
              data-testid="agent-send"
              onClick={send}
              disabled={!canSend}
              title={busy ? '发送补充要求' : '发送（Enter）'}
              aria-label={busy ? '发送补充要求' : '发送指令'}
            >
              <PanelIcon name="arrow-up" size={16} />
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}
