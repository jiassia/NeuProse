import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { Check, ChevronUp, Settings } from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import type { AiSettings } from '@neuprose/ai-provider/browser'
import {
  aiModelPickerGroups,
  aiModelPickerSelection,
  withAiModelSelection,
  type AiModelPickerSelection,
} from './ai-model-picker-options'
import { ProviderLogo } from './provider-logos'
import { useDismissablePopover } from './popover-dismiss'
import { AI_MODEL_PICKER_STRINGS } from './strings-ai-model-picker'

export interface AiModelPickerBridge {
  readonly getSettings: () => Promise<AiSettings>
  readonly setSettings: (settings: AiSettings) => Promise<void>

  readonly onSettingsChanged?: ((handler: () => void) => () => void) | undefined

  readonly openModelSettings?: (() => Promise<void> | void) | undefined
}

export function AiModelPicker({
  bridge,
  lang,
}: {
  readonly bridge: AiModelPickerBridge
  readonly lang: Lang
}): React.JSX.Element | null {
  const strings = AI_MODEL_PICKER_STRINGS[lang] ?? AI_MODEL_PICKER_STRINGS.en
  const [settings, setSettings] = useState<AiSettings | null>(null)
  const [open, setOpen] = useState(false)
  const [popStyle, setPopStyle] = useState<React.CSSProperties>({})
  const chipRef = useRef<HTMLButtonElement | null>(null)
  const popRef = useRef<HTMLDivElement | null>(null)

  const refresh = useCallback(() => {
    Promise.resolve()
      .then(() => bridge.getSettings())
      .then(setSettings, () => {})
  }, [bridge])

  useEffect(() => {
    refresh()
    window.addEventListener('focus', refresh)
    let off: (() => void) | undefined
    try {
      off = bridge.onSettingsChanged?.(refresh)
    } catch {
      off = undefined
    }
    return () => {
      window.removeEventListener('focus', refresh)
      off?.()
    }
  }, [bridge, refresh])

  const close = useCallback(() => setOpen(false), [])
  useDismissablePopover(open, close, {
    inside: () => [chipRef.current, popRef.current],
  })

  const groups = useMemo(() => (settings ? aiModelPickerGroups(settings) : []), [settings])
  const current = settings ? aiModelPickerSelection(settings) : null
  const sameGroup = (g: { id: string; endpoint?: string | undefined }) =>
    g.id === current?.provider && (g.id !== 'custom' || g.endpoint === current?.endpoint)
  const currentUsable = groups.some(sameGroup)

  const updatePopPosition = useCallback(() => {
    const rect = chipRef.current?.getBoundingClientRect()
    if (!rect) return

    const left = Math.max(8, Math.min(rect.left, window.innerWidth - 284))
    const bottom = Math.max(8, window.innerHeight - rect.top + 6)
    setPopStyle({ left, bottom })
  }, [])

  useEffect(() => {
    if (!open) return
    updatePopPosition()
    window.addEventListener('resize', updatePopPosition)
    return () => window.removeEventListener('resize', updatePopPosition)
  }, [open, updatePopPosition])

  const toggle = () => {
    if (!open) updatePopPosition()
    setOpen((v) => !v)
  }

  const pick = (sel: AiModelPickerSelection) => {
    setOpen(false)
    if (!settings) return
    const next = withAiModelSelection(settings, sel)
    setSettings(next)
    void bridge.setSettings(next).catch(() => {})
  }

  const manage = () => {
    setOpen(false)
    void bridge.openModelSettings?.()
  }

  if (!settings) return null
  const chipText =
    currentUsable && current
      ? current.model || (groups.find(sameGroup)?.label ?? '')
      : strings.choose

  return (
    <div
      className="ai-model-picker"
      onKeyDown={(e) => {
        if (e.key === 'Escape' && open) {
          e.stopPropagation()
          setOpen(false)
          chipRef.current?.focus()
        }
      }}
    >
      <button
        ref={chipRef}
        type="button"
        className={`ai-model-chip${open ? ' open' : ''}`}
        onClick={toggle}
        aria-haspopup="listbox"
        aria-expanded={open}
        data-tip={`${strings.title}: ${chipText}`}
        aria-label={`${strings.title}: ${chipText}`}
      >
        {currentUsable && current && <ProviderLogo id={current.provider} />}
        <span className="ai-model-chip-text">{chipText}</span>
        <ChevronUp className="ai-model-chip-caret" size={11} strokeWidth={1.75} aria-hidden />
      </button>
      {open &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={popRef}
            className="ai-model-pop"
            role="listbox"
            aria-label={strings.title}
            style={popStyle}
          >
            <div className="ai-model-pop-list">
              {groups.map((g) => (
                <div key={g.endpoint ? `${g.id}:${g.endpoint}` : g.id} className="ai-model-group">
                  <div className="ai-model-group-head">
                    <ProviderLogo id={g.id} />
                    <span>{g.label}</span>
                  </div>
                  {(g.models.length > 0 ? g.models : ['']).map((m) => {
                    const selected = sameGroup(g) && current?.model === m
                    return (
                      <button
                        key={`${g.id}:${g.endpoint ?? ''}:${m}`}
                        type="button"
                        role="option"
                        aria-selected={selected}
                        className={`ai-model-item${selected ? ' selected' : ''}`}
                        onClick={() => pick({ provider: g.id, endpoint: g.endpoint, model: m })}
                      >
                        <span className="ai-model-item-text">{m || g.label}</span>
                        {selected && <Check size={13} strokeWidth={1.75} aria-hidden />}
                      </button>
                    )
                  })}
                </div>
              ))}
            </div>
            {bridge.openModelSettings && (
              <button type="button" className="ai-model-item ai-model-manage" onClick={manage}>
                <Settings size={14} strokeWidth={1.75} aria-hidden />
                <span className="ai-model-item-text">{strings.manage}</span>
              </button>
            )}
          </div>,
          document.body,
        )}
    </div>
  )
}
