import React, { useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { MenuPopover, type MenuLeafItem } from '../menu'
import { Check, ChevronDown, FileText, Folder, Shield, ShieldAlert, ShieldCheck, Star } from 'lucide-react'
import { ribbonCommonEn, ribbonCommonZh, ribbonCommonzhTW, type Lang } from '@neuprose/i18n'
import { extensionManagerLabels } from '../i18n/strings-extension-manager'
import { PanelIcon } from './panel-icons'
import { AiV3ToolPalette, type PaletteKeys } from './AiV3ToolPalette'
import { usePromptPrediction } from '../inline-completion'
import { tV3Panel } from './i18n/strings-panel'
import type { AiV3PanelProps, DocumentKind, QuotedMessageItem } from './types'

// Read only the token up to the caret. Text to its right belongs to the draft.
function slashAtCaret(input: HTMLTextAreaElement) {
  const { value, selectionStart: caret, selectionEnd } = input
  if (caret !== selectionEnd) return null
  const match = /(?:^|\s)([/／])([^\s/／]*)$/u.exec(value.slice(0, caret))
  if (!match) return null
  const query = match[2]!
  const start = caret - query.length - 1
  return { input, value, caret, query, draft: value.slice(0, start) + value.slice(caret) }
}

export interface AiV3ComposerProps {
  readonly onOpenScope?: ((button: HTMLButtonElement) => void) | undefined
  readonly heading?: string | undefined
  readonly placeholder?: string | undefined
  readonly starters?: React.ReactNode
  readonly fileRail?: React.ReactNode
  readonly attachmentPrompt?: string | undefined

  readonly prompt: string

  readonly onPromptChange: (val: string) => void

  readonly onSend: AiV3PanelProps['onSend']

  readonly onStop?: (() => void) | undefined
  readonly stopping?: boolean

  readonly busy: boolean
  readonly disabled?: boolean | undefined
  readonly scopeName?: string | undefined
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

const fileLabels = {
  zh: ribbonCommonZh.ribbonTabFile,
  'zh-TW': ribbonCommonzhTW.ribbonTabFile,
  en: ribbonCommonEn.ribbonTabFile,
} satisfies Record<Lang, string>

function AddMenu({
  lang,
  onPickAttachments,
  onPickDirectory,
  onOpenSkillsModal,
  onOpenTools,
}: {
  readonly lang: Lang
  readonly onPickAttachments?: (() => void) | undefined
  readonly onPickDirectory?: (() => void) | undefined
  readonly onOpenSkillsModal?: (() => void) | undefined
  readonly onOpenTools?: (() => void) | undefined
}) {
  const [anchor, setAnchor] = useState<HTMLButtonElement | null>(null)
  const initialFocus = useRef<'first' | 'last' | undefined>(undefined)
  const close = () => setAnchor(null)
  const { tools, skillItem } = React.useMemo(() => extensionManagerLabels(lang), [lang])
  const items: MenuLeafItem[] = []
  const add = (id: string, icon: React.ComponentProps<typeof PanelIcon>['name'], label: string, compactLabel: string, run?: () => void) => {
    if (run) items.push({ id, testId: 'agent-add-' + id, label, compactLabel, icon: <PanelIcon name={icon} size={16} />, onSelect: run })
  }
  add('attachment', 'paperclip', tV3Panel(lang, 'agentFile'), fileLabels[lang], onPickAttachments)
  add('folder', 'folder', tV3Panel(lang, 'agentDirectory'), tV3Panel(lang, 'folderHeader'), onPickDirectory)
  add('tools', 'terminal', tV3Panel(lang, 'agentTools'), tools, onOpenTools)
  add('skill', 'sparkles', tV3Panel(lang, 'agentSkill'), skillItem, onOpenSkillsModal)
  if (!items.length) return null
  const label = tV3Panel(lang, 'agentAdd')
  return (
    <div className="asp-menu-anchor">
      <button
        type="button"
        className="asp-tool-btn"
        aria-label={label}
        title={label}
        aria-haspopup="menu"
        aria-expanded={!!anchor}
        data-testid="agent-add-menu"
        onClick={event => {
          initialFocus.current = event.detail === 0 ? 'first' : undefined
          setAnchor(anchor ? null : event.currentTarget)
        }}
        onKeyDown={event => {
          if (event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return
          event.preventDefault()
          initialFocus.current = event.key === 'ArrowUp' ? 'last' : 'first'
          setAnchor(event.currentTarget)
        }}
      >
        <PanelIcon name="plus" size={18} />
      </button>
      {typeof document !== 'undefined' && createPortal(
        <MenuPopover
          open={!!anchor}
          anchorEl={anchor}
          avoidOverlap={anchor?.closest<HTMLElement>('.asp-composer-card')}
          initialFocus={initialFocus.current}
          className="asp-add-menu"
          ariaLabel={label}
          items={items}
          onClose={close}
        />,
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
      desc: tV3Panel(lang, 'agentAskRule'),
    },
    {
      value: 'auto',
      label: tV3Panel(lang, 'commandModeAuto'),
      desc: tV3Panel(lang, 'agentAutoRule'),
    },
    {
      value: 'full',
      label: tV3Panel(lang, 'commandModeFull'),
      desc: tV3Panel(lang, 'agentFullRule'),
    },
  ]

  const currentLabel = options.find(option => option.value === mode)!.label
  const currentTip = tV3Panel(
    lang,
    mode === 'full' ? 'commandModeTipFull' : mode === 'ask' ? 'commandModeTipAsk' : 'commandModeTipAuto',
  )

  const interactive = Boolean(onChange)
  const modeMenuTitle = tV3Panel(lang, 'agentApproval')
  const modeAriaLabel = modeMenuTitle + (lang === 'en' ? ': ' : '：') + currentLabel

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
          aria-label={tV3Panel(lang, 'agentChooseApproval')}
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

type SurfaceProps = { centered: boolean; children: React.ReactNode }

// Capture only a change of placement, before React changes the surrounding
// layout. A second move starts at the visible position of the first one.
class ComposerSurface extends React.Component<SurfaceProps, {}, DOMRect | null> {
  private readonly card = React.createRef<HTMLDivElement>()
  private move?: Animation

  getSnapshotBeforeUpdate(previous: SurfaceProps) {
    const el = this.card.current
    if (previous.centered === this.props.centered || !el?.animate ||
        window.matchMedia?.('(prefers-reduced-motion: reduce)').matches) return null
    return el.getBoundingClientRect()
  }

  componentDidUpdate(previous: SurfaceProps, _state: unknown, before?: DOMRect | null) {
    if (previous.centered === this.props.centered) return
    this.move?.cancel()
    const el = this.card.current
    if (!el || !before?.width) return
    const after = el.getBoundingClientRect()
    if (!after.width) return
    const dx = (before.left + before.right - after.left - after.right) / 2
    const dy = before.top - after.top
    if (Math.abs(dx) + Math.abs(dy) < 1) return
    const style = getComputedStyle(el)
    const duration = parseFloat(style.getPropertyValue('--as-motion-sheet'))
    if (!(duration > 0)) return
    this.move = el.animate(
      [{ transform: `translate(${dx}px, ${dy}px)` }, { transform: 'none' }],
      { duration, easing: style.getPropertyValue('--as-ease-out').trim() || 'ease-out' },
    )
  }

  componentWillUnmount() { this.move?.cancel() }

  render() {
    return <div className="ai-v3-composer-shell asp-composer-card" ref={this.card}>{this.props.children}</div>
  }
}

export function AiV3Composer({
  onOpenScope,
  heading,
  placeholder,
  starters,
  prompt,
  onPromptChange,
  onSend,
  onStop,
  stopping = false,
  busy,
  disabled = false,
  scopeName,
  editTarget,
  activeEditTarget,
  workspaceScopeLabel,
  scopeQuote,
  quotedMessage,
  onDismissQuotedMessage,
  attachments = [],
  fileRail,
  attachmentPrompt,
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
  const composing = useRef(false)
  const paletteKeys = useRef<PaletteKeys>(null)
  const [buttonOpen, setButtonOpen] = useState(false)
  const [slash, setSlash] = useState<ReturnType<typeof slashAtCaret>>(null)
  // Keep the current list mounted while an IME edits provisional text.
  const inline = slash?.value === prompt || composing.current ? slash : null
  const closePalette = () => {
    setSlash(null)
    setButtonOpen(false)
  }
  const openPalette = onListTools ? () => {
    setSlash(null)
    setButtonOpen(true)
  } : undefined
  const previousScope = useRef(promptScopeKey)
  useEffect(() => {
    // The first conversation id can arrive after the user has already typed "/".
    if (previousScope.current && previousScope.current !== promptScopeKey) closePalette()
    previousScope.current = promptScopeKey
  }, [promptScopeKey])
  useEffect(() => {
    if (slash && slash.value !== prompt && !composing.current) setSlash(null)
  }, [prompt, slash])
  usePromptPrediction({
    ref: textareaRef,
    blocked: busy || disabled || buttonOpen || !!slash,
    scopeKey: `agent:${promptScopeKey ?? ''}`,
  })

  const trimmed = prompt.trim() || attachmentPrompt || ''
  const bareSlash = /(?:^|\s)[/／]\s*$/u.test(prompt)
  const canSend = !disabled && !inline && !bareSlash && Boolean(trimmed)
  // The task model (writing vs long-form planning) is matched automatically per run in useAgentRuntime.send.
  const send = () => {
    if (canSend && !composing.current) onSend(trimmed)
  }
  const focusInput = () => textareaRef.current?.focus()
  const scope = editTarget
    ? tV3Panel(lang, 'agentTarget', { name: editTarget.title })
    : workspaceScopeLabel ?? scopeName ?? tV3Panel(lang, 'agentNoTarget')
  const ScopeIcon = editTarget || documentKind !== 'workspace' ? FileText : workspaceScopeLabel ? Folder : Star
  const scopeLabel = <>
    <ScopeIcon size={13} aria-hidden="true" />
    <span title={scope}>{scope}</span>
  </>
  const sendLabel = tV3Panel(lang, busy ? 'agentSendMore' : 'agentSend')

  return (
    <div className="ai-v3-composer asp-composer">
      {heading && <h2 className="asp-heading">{heading}</h2>}
      {(buttonOpen || inline) && createPortal(
        <AiV3ToolPalette
          key={promptScopeKey}
          documentKind={documentKind}
          lang={lang}
          inline={inline}
          keysRef={paletteKeys}
          loadTools={onListTools}
          onDismiss={closePalette}
          onInvoke={onSend}
          onCreateTool={
            onOpenExtensions
              ? () => {
                  closePalette()
                  onOpenExtensions()
                }
              : undefined
          }
          onClose={() => {
            closePalette()
            focusInput()
          }}
        />,
        textareaRef.current?.closest('.asp-panel') ?? document.body,
      )}
      <ComposerSurface centered={Boolean(heading)}>
        {(scopeName || editTarget !== undefined || commandMode) && (
          <div className="asp-context-row">
            {onOpenScope ? (
              <button type="button" className="ai-v3-composer-target" data-testid="agent-scope"
                title={tV3Panel(lang, 'agentScope')} aria-haspopup="dialog"
                onClick={event => onOpenScope(event.currentTarget)}>
                {scopeLabel}
                <ChevronDown size={12} aria-hidden="true" />
              </button>
            ) : <div className="ai-v3-composer-target" aria-live="polite">{scopeLabel}</div>}
            {commandMode && <CommandModeDropdown mode={commandMode} lang={lang} onChange={onChangeCommandMode} />}
          </div>
        )}
        {activeEditTarget && activeEditTarget.documentId !== editTarget?.documentId && (
          <div className="asp-running-target" title={activeEditTarget.title}>
            {tV3Panel(lang, 'agentRunningTarget', { name: activeEditTarget.title })}
          </div>
        )}
        {scopeQuote && (
          <QuoteCard
            label={scopeQuote.label}
            dismissLabel={tV3Panel(lang, 'agentClearSelection')}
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
              <div className="ai-v3-composer-quote-preview asp-quote-body" role="region" aria-label={tV3Panel(lang, 'agentQuotePreview')} tabIndex={0}>
                {scopeQuote.preview}
              </div>
            ) : scopeQuote.excerpt ? (
              <div className="ai-v3-composer-quote-excerpt asp-quote-body" role="region" aria-label={tV3Panel(lang, 'agentQuoteBody')} tabIndex={0}>
                {scopeQuote.excerpt}
              </div>
            ) : null}
          </QuoteCard>
        )}

        {quotedMessage && (
          <QuoteCard
            label={tV3Panel(lang, 'agentQuote', { name: quotedMessage.label })}
            dismissLabel={tV3Panel(lang, 'agentClearMessage')}
            onDismiss={
              onDismissQuotedMessage
                ? () => {
                    onDismissQuotedMessage()
                    focusInput()
                  }
                : undefined
            }
          >
            <div className="ai-v3-composer-quote-excerpt asp-quote-body" role="region" aria-label={tV3Panel(lang, 'agentQuoteMessage')} tabIndex={0}>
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
                removeLabel={tV3Panel(lang, 'agentRemoveFile', { name: att.name })}
                onRemove={onRemoveAttachment ? () => onRemoveAttachment(idx) : undefined}
              />
            ))}
            {attachedSkills.map((sk) => (
              <Chip
                key={`sk-${sk.id}`}
                icon="sparkles"
                label={sk.name}
                className="ai-v3-skill-chip is-skill"
                removeLabel={tV3Panel(lang, 'agentRemoveSkill', { name: sk.name })}
                onRemove={onRemoveSkill ? () => onRemoveSkill(sk.id) : undefined}
              />
            ))}
          </div>
        )}

        {fileRail}
        <textarea
          ref={textareaRef}
          className="ai-v3-textarea asp-input"
          data-menu-input=""
          aria-label={tV3Panel(lang, 'agentInput')}
          aria-keyshortcuts="Enter"
          placeholder={attachmentPrompt ?? placeholder ?? tV3Panel(lang, busy ? 'agentFollow' : 'agentPlaceholder')}
          value={prompt}
          onCompositionStart={() => { composing.current = true }}
          onCompositionEnd={event => {
            composing.current = false
            setSlash(slashAtCaret(event.currentTarget))
          }}
          onSelect={event => {
            if (!inline || composing.current) return
            const input = event.currentTarget
            if (input.value === inline.value && (input.selectionStart !== inline.caret || input.selectionEnd !== inline.caret))
              setSlash(slashAtCaret(input))
          }}
          onBlur={() => { composing.current = false }}
          onChange={(e) => {
            const input = e.currentTarget
            const event = e.nativeEvent as InputEvent
            const firstInsert = !prompt && !composing.current && !event.isComposing
            // Chromium can leave the caret at zero if typing starts while
            // the dock is opening. Only repair a fresh, complete insertion.
            if (firstInsert && input.value && event.inputType === 'insertText' &&
                event.data === input.value && input.selectionEnd === 0) {
              input.setSelectionRange(input.value.length, input.value.length)
            }
            onPromptChange(input.value)
            if (!composing.current && !event.isComposing) setSlash(slashAtCaret(input))
          }}
          onKeyDown={(e) => {
            if (composing.current || e.nativeEvent.isComposing || e.keyCode === 229 || e.defaultPrevented) return
            if (inline && e.key === 'Tab') closePalette()
            if (inline && !e.shiftKey && !e.altKey && !e.ctrlKey && !e.metaKey &&
                ['ArrowUp', 'ArrowDown', 'Escape', 'Enter'].includes(e.key)) {
              e.preventDefault()
              e.stopPropagation()
              if (e.key !== 'Enter' || !e.repeat) paletteKeys.current?.(e.key)
              return
            }
            if (e.key === 'Enter' && !e.shiftKey && !e.altKey) {
              e.preventDefault()
              if (e.repeat) return
              if (bareSlash) setSlash(slashAtCaret(e.currentTarget))
              else send()
            }
          }}
          rows={1}
        />

        <div className="ai-v3-composer-toolbar asp-composer-bar">
          <div className="asp-composer-leading">
            <AddMenu
              lang={lang}
              onPickAttachments={onPickAttachments}
              onPickDirectory={onPickDirectory}
              onOpenSkillsModal={onOpenSkillsModal}
              onOpenTools={openPalette}
            />
            {onPickAttachments && (
              <button type="button" className="asp-tool-btn asp-attach-direct" data-testid="agent-attach-direct"
                onClick={onPickAttachments} title={tV3Panel(lang, 'agentAttachHint')} aria-label={tV3Panel(lang, 'agentFile')}>
                <PanelIcon name="paperclip" size={17} />
              </button>
            )}
            {renderModelPicker && <div className="asp-model-slot">{renderModelPicker()}</div>}
          </div>
          <div className="asp-composer-trailing">
            {busy && onStop && (
              <button
                type="button"
                className="ai-v3-send-stop-btn stop asp-round-btn is-stop"
                onClick={onStop}
                disabled={stopping}
                aria-busy={stopping}
                title={tV3Panel(lang, stopping ? 'agentStateStopping' : 'agentStop')}
                aria-label={tV3Panel(lang, stopping ? 'agentStateStopping' : 'agentStop')}
                data-testid="agent-stop"
              >
                <PanelIcon name="stop" size={14} />
              </button>
            )}
            {(!busy || !onStop || trimmed) && <button
              type="button"
              className="ai-v3-send-stop-btn send asp-round-btn is-send"
              data-testid="agent-send"
              onClick={send}
              disabled={!canSend}
              title={busy ? sendLabel : tV3Panel(lang, 'agentKeys')}
              aria-label={sendLabel}
            >
              <PanelIcon name="arrow-up" size={19} />
            </button>}
          </div>
        </div>
      </ComposerSurface>
      {starters}
    </div>
  )
}
