import React, { useEffect, useRef } from 'react'
import { IconEnter, IconSend, IconStop } from './icons'
import { useAiPanelPrefs } from './ai-panel-prefs-store'

const MAX_TEXTAREA_HEIGHT = 168

export function AiComposer({
  value,
  busy,
  placeholder,
  hintIdle,
  hintBusy,
  hintIdleTitle,
  sendLabel,
  stopLabel,
  ariaLabel,
  header,
  queueStrip,
  footerStart,
  iconOnly = false,
  sendIconEnabled,
  sendIconDisabled,
  stopIcon,
  textareaRef,
  onChange,
  onSend,
  onQueue,
  queuePlaceholder,
  onStop,
  onPasteFiles,
  onPasteText,
}: {
  readonly value: string
  readonly busy: boolean
  readonly placeholder: string
  readonly hintIdle: string
  readonly hintBusy: string
  readonly hintIdleTitle?: string | undefined
  readonly sendLabel: string
  readonly stopLabel: string
  readonly ariaLabel?: string | undefined

  readonly header?: React.ReactNode

  readonly queueStrip?: React.ReactNode

  readonly footerStart?: React.ReactNode

  readonly iconOnly?: boolean | undefined

  readonly sendIconEnabled?: React.ReactNode
  readonly sendIconDisabled?: React.ReactNode

  readonly stopIcon?: React.ReactNode

  readonly textareaRef?: React.RefObject<HTMLTextAreaElement | null> | undefined
  readonly onChange: (next: string) => void
  readonly onSend: () => void

  readonly onQueue?: (() => void) | undefined

  readonly queuePlaceholder?: string | undefined
  readonly onStop: () => void

  readonly onPasteFiles?: ((files: File[]) => void) | undefined

  readonly onPasteText?: ((text: string) => boolean) | undefined
}): React.JSX.Element {
  const innerRef = useRef<HTMLTextAreaElement | null>(null)
  const ref = textareaRef ?? innerRef
  const canSend = value.trim().length > 0 && !busy
  const { spellcheck } = useAiPanelPrefs()

  useEffect(() => {
    const ta = ref.current
    if (!ta) return
    if (value === '') {
      ta.style.height = ''
      return
    }
    ta.style.height = 'auto'
    ta.style.height = `${Math.min(ta.scrollHeight, MAX_TEXTAREA_HEIGHT)}px`
  }, [value, ref])

  return (
    <div className="ai-input-box">
      {queueStrip}
      {header}
      <textarea
        ref={ref}
        value={value}
        placeholder={busy && onQueue && queuePlaceholder ? queuePlaceholder : placeholder}
        aria-label={ariaLabel}
        rows={1}
        dir="auto"
        spellCheck={spellcheck}
        onChange={(e) => onChange(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
            e.preventDefault()
            if (canSend) onSend()
            else if (busy && onQueue) onQueue()
          } else if (e.key === 'Escape' && busy) {
            e.preventDefault()
            onStop()
          }
        }}
        onPaste={(e) => {
          const files = Array.from(e.clipboardData.files)
          if (files.length > 0) {
            if (!onPasteFiles) return
            e.preventDefault()
            onPasteFiles(files)
            return
          }
          const text = e.clipboardData.getData('text/plain')
          if (text && onPasteText?.(text)) e.preventDefault()
        }}
      />
      <div className="ai-input-footer">
        {footerStart}
        {!iconOnly && (
          <span className="ai-input-hint" title={busy ? undefined : hintIdleTitle}>
            {busy ? hintBusy : hintIdle}
          </span>
        )}
        {busy ? (
          <button
            className="ai-send-btn ai-stop-btn"
            onClick={onStop}
            title={stopLabel}
            aria-label={stopLabel}
          >
            {iconOnly ? (stopIcon ?? <IconStop size={16} />) : <IconStop size={16} />}
            {!iconOnly && stopLabel}
          </button>
        ) : (
          <button
            className="ai-send-btn"
            onClick={onSend}
            disabled={!canSend}
            title={sendLabel}
            aria-label={sendLabel}
          >
            {iconOnly ? (
              ((canSend ? sendIconEnabled : (sendIconDisabled ?? sendIconEnabled)) ?? (
                <IconEnter size={16} />
              ))
            ) : (
              <IconSend size={16} />
            )}
            {!iconOnly && sendLabel}
          </button>
        )}
      </div>
    </div>
  )
}
