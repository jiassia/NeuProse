import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'
import { useDismissablePopover } from '../popover-dismiss'
import { onExtensionChanges } from './extension-changes'
import React, { useEffect, useMemo, useRef, useState } from 'react'
import type { AgentToolCategory, AgentToolPaletteEntry } from '../../../../packages/agent-runtime/src/ui-contracts'
import { PanelIcon, type PanelIconName } from './panel-icons'
import {
  composeToolInvocation,
  ENUM_LABELS,
  groupTools,
  matchesToolQuery,
  parseToolArgs,
  toolFields,
  type ToolField,
} from './tool-invocation'
import type { DocumentKind } from './types'
import { Dropdown } from '../dropdown'

const CATEGORY_ICON: Record<AgentToolCategory, PanelIconName> = {
  content: 'doc',
  format: 'pencil',
  insert: 'plus',
  review: 'quote',
  slides: 'photo',
  sheets: 'chart',
  pdf: 'doc',
  files: 'folder',
  search: 'search',
  media: 'photo',
  run: 'terminal',
  agents: 'person-2',
  tools: 'gear',
  system: 'gear',
}

export type PaletteKeys = (key: string) => void

interface InlineQuery {
  input: HTMLTextAreaElement
  query: string
  draft: string
  caret: number
}

// The portal is a direct child of the panel. Respect its clipping edge and
// the live card size (including quotes, attachments and multiline drafts).
function useInlinePosition(ref: React.RefObject<HTMLDivElement | null>, input?: HTMLTextAreaElement) {
  React.useLayoutEffect(() => {
    const popup = ref.current
    const panel = input?.closest<HTMLElement>('.asp-panel')
    const card = input?.closest<HTMLElement>('.asp-composer-card')
    if (!input || !popup || !panel || !card) return
    const header = panel.querySelector<HTMLElement>('[data-menu-header]') ?? panel.querySelector<HTMLElement>('.asp-bar')
    const place = () => {
      const frame = panel.getBoundingClientRect()
      const box = card.getBoundingClientRect()
      const top = Math.max(frame.top, 0, header?.getBoundingClientRect().bottom ?? 0) + 6
      const bottom = Math.min(window.innerHeight, frame.bottom) - 6
      const above = box.top - top - 6
      const below = bottom - box.bottom - 6
      const field = input.getBoundingClientRect()
      // In very short docks use the space up to the field, including the
      // context row if necessary. The text and insertion point stay visible.
      const tight = Math.max(above, below) < 64
      const upperEdge = tight ? field.top - 3 : box.top - 6
      const lowerEdge = tight ? field.bottom + 3 : box.bottom + 6
      const topLimit = tight && upperEdge - top < 64 ? Math.max(0, frame.top) + 4 : top
      const flip = upperEdge - topLimit < 110 && bottom - lowerEdge > upperEdge - topLimit
      const boundary = flip ? lowerEdge : upperEdge
      popup.style.left = (box.left - frame.left - panel.clientLeft) + 'px'
      popup.style.width = box.width + 'px'
      popup.style.top = flip ? (boundary - frame.top - panel.clientTop) + 'px' : 'auto'
      popup.style.bottom = flip ? 'auto' : (frame.bottom - boundary - panel.clientTop) + 'px'
      popup.style.maxHeight = Math.max(0, Math.min(308, flip ? bottom - boundary : boundary - topLimit)) + 'px'
      popup.style.transformOrigin = flip ? 'top center' : 'bottom center'
    }
    place()
    const observer = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(place) : undefined
    for (const node of [card, panel, input, header, card.parentElement]) if (node) observer?.observe(node)
    window.addEventListener('resize', place)
    // Center-to-footer moves use the Web Animations API, not a CSS resize.
    const moves = card.getAnimations?.() ?? []
    for (const move of moves) move.addEventListener('finish', place)
    return () => {
      observer?.disconnect()
      window.removeEventListener('resize', place)
      for (const move of moves) move.removeEventListener('finish', place)
      for (const prop of ['left', 'width', 'top', 'bottom', 'max-height', 'transform-origin'])
        popup.style.removeProperty(prop)
    }
  }, [ref, input])
}

export interface AiV3ToolPaletteProps {
  readonly lang?: Lang
  readonly inline?: InlineQuery | null
  readonly keysRef?: React.Ref<PaletteKeys>
  readonly documentKind: DocumentKind | 'workspace'
  readonly loadTools?: (() => Promise<readonly AgentToolPaletteEntry[]>) | undefined

  readonly onInvoke: (text: string) => void
  readonly onClose: () => void
  readonly onDismiss?: () => void
  readonly onCreateTool?: (() => void) | undefined
  readonly initialQuery?: string
}

function FieldInput({
  lang,
  field,
  value,
  error,
  onChange,
  autoFocus,
}: {
  readonly lang: Lang
  readonly field: ToolField
  readonly value: string | boolean | undefined
  readonly error?: string | undefined
  readonly onChange: (value: string | boolean) => void
  readonly autoFocus?: boolean
}) {
  const id = `asp-tool-field-${field.key}`
  const label = (
    <span className="asp-field-label">
      {field.label}
      {field.required && <span className="asp-field-required"> {tV3Panel(lang, 'paletteRequired')}</span>}
    </span>
  )
  if (field.kind === 'boolean')
    return (
      <label className="asp-field asp-field-switch" htmlFor={id}>
        {label}
        <input
          id={id}
          type="checkbox"
          role="switch"
          className="asp-switch"
          checked={value === true}
          onChange={(event) => onChange(event.target.checked)}
        />
      </label>
    )
  const choice = field.kind === 'scope' || field.kind === 'enum'
  return (
    // Dropdown has no id prop; its trigger is the label's first labelable descendant instead.
    <label className="asp-field" htmlFor={choice ? undefined : id}>
      {label}
      {choice ? (
        <Dropdown
          className="asp-field-dropdown"
          ariaLabel={field.label}
          value={typeof value === 'string' ? value : ''}
          onPick={onChange}
          options={
            field.kind === 'scope'
              ? [
                  { value: '', label: tV3Panel(lang, 'paletteScope') },
                  { value: 'selection', label: tV3Panel(lang, 'paletteSelection') },
                  { value: 'document', label: tV3Panel(lang, 'paletteDocument') },
                ]
              : [
                  { value: '', label: field.required ? tV3Panel(lang, 'paletteChoose') : tV3Panel(lang, 'paletteDefault') },
                  ...(field.options ?? []).map((option) => ({
                    value: option,
                    label: ENUM_LABELS[option] ?? option,
                  })),
                ]
          }
        />
      ) : field.kind === 'textarea' || field.kind === 'json' ? (
        <textarea
          id={id}
          className="asp-field-input is-multiline"
          rows={field.kind === 'json' ? 3 : 4}
          value={typeof value === 'string' ? value : ''}
          placeholder={field.kind === 'json' ? tV3Panel(lang, 'paletteJson') : field.description}
          autoFocus={autoFocus}
          onChange={(event) => onChange(event.target.value)}
        />
      ) : (
        <input
          id={id}
          className="asp-field-input"
          inputMode={field.kind === 'number' || field.kind === 'integer' ? 'decimal' : undefined}
          value={typeof value === 'string' ? value : ''}
          placeholder={field.description}
          autoFocus={autoFocus}
          onChange={(event) => onChange(event.target.value)}
        />
      )}
      {error ? (
        <span className="asp-field-error" role="alert">
          {error}
        </span>
      ) : field.description && field.kind !== 'text' ? (
        <span className="asp-field-hint">{field.description}</span>
      ) : null}
    </label>
  )
}

export function AiV3ToolPalette({
  lang = 'zh',
  inline,
  keysRef,
  documentKind,
  loadTools,
  onInvoke,
  onClose,
  onCreateTool,
  onDismiss,
  initialQuery = '',
}: AiV3ToolPaletteProps): React.JSX.Element {
  const [tools, setTools] = useState<readonly AgentToolPaletteEntry[] | null>(null)
  const [loadError, setLoadError] = useState(false)
  const [search, setQuery] = useState(initialQuery)
  const query = inline?.query ?? search
  const [attempt, retry] = React.useReducer((n: number) => n + 1, 0)
  const listId = React.useId()
  const [active, setActive] = useState(0)
  const [picked, setPicked] = useState<AgentToolPaletteEntry | null>(null)
  const [values, setValues] = useState<Record<string, string | boolean>>({})
  const [note, setNote] = useState('')
  const [errors, setErrors] = useState<Record<string, string>>({})
  const listRef = useRef<HTMLDivElement>(null)
  const dialogRef = useRef<HTMLDivElement>(null)
  const anchor = picked ? undefined : inline?.input
  useInlinePosition(dialogRef, anchor)
  useDismissablePopover(true, onDismiss ?? onClose, { inside: () => [dialogRef.current, anchor] })

  useEffect(() => {
    setTools(null)
    setLoadError(false)
    if (!loadTools) return
    let generation = 0
    let timer: ReturnType<typeof setTimeout> | undefined
    const refresh = async (first = true) => {
      clearTimeout(timer)
      const version = ++generation
      try {
        const list = await loadTools()
        if (version !== generation) return
        setTools(list)
        setLoadError(false)
        // A conversation can still be opening when the first slash arrives.
        if (!list.length && first) timer = setTimeout(() => void refresh(false), 750)
      } catch {
        if (version === generation) {
          setTools(null)
          setLoadError(true)
        }
      }
    }
    void refresh()
    const off = onExtensionChanges(() => void refresh())
    return () => {
      ++generation
      clearTimeout(timer)
      off?.()
    }
  }, [loadTools, attempt])

  const sections = useMemo(() => {
    const needle = query.trim().toLocaleLowerCase()
    return groupTools(tools ?? [], documentKind).map(section => {
      const label = tV3Panel(lang, `palette_${section.category}`)
      const matches = label.toLocaleLowerCase().includes(needle)
      return { ...section, label, tools: matches ? section.tools : section.tools.filter(tool => matchesToolQuery(tool, query)) }
    }).filter(section => section.tools.length)
  }, [tools, documentKind, query, lang])
  const flat = useMemo(() => sections.flatMap((section) => section.tools), [sections])
  const selected = Math.min(active, Math.max(0, flat.length - 1))
  const activeId = flat[selected] ? listId + '-' + selected : undefined
  const fields = useMemo(() => toolFields(picked?.inputSchema), [picked])

  React.useLayoutEffect(() => {
    const dialog = dialogRef.current
    if (picked && dialog && !dialog.contains(document.activeElement)) {
      dialog.querySelector<HTMLElement>('form .asp-field :is(input,textarea,button)')?.focus({ preventScroll: true })
    }
  }, [picked])

  React.useLayoutEffect(() => setActive(0), [query, tools])
  React.useLayoutEffect(() => {
    if (!anchor) return
    anchor.setAttribute('aria-controls', listId)
    anchor.setAttribute('aria-autocomplete', 'list')
    if (activeId) anchor.setAttribute('aria-activedescendant', activeId)
    return () => {
      anchor.removeAttribute('aria-controls')
      anchor.removeAttribute('aria-autocomplete')
      anchor.removeAttribute('aria-activedescendant')
    }
  }, [anchor, listId, activeId])

  React.useLayoutEffect(() => {
    const list = listRef.current
    const row = list?.querySelector<HTMLElement>(`[data-index="${selected}"]`)
    if (!row || !list) return
    const box = row.getBoundingClientRect()
    const viewport = list.getBoundingClientRect()
    if (box.top < viewport.top) list.scrollTop -= viewport.top - box.top
    else if (box.bottom > viewport.bottom) list.scrollTop += box.bottom - viewport.bottom
  }, [selected, flat, picked])

  const back = () => {
    setPicked(null)
    if (inline) {
      inline.input.focus({ preventScroll: true })
      inline.input.setSelectionRange(inline.caret, inline.caret)
    }
  }

  const choose = (tool: AgentToolPaletteEntry) => {
    setPicked(tool)
    setValues({})
    setErrors({})
    setNote(inline?.draft.trim() ?? '')
  }

  const submit = () => {
    if (!picked) return
    const parsed = parseToolArgs(fields, values)
    setErrors(parsed.errors)
    if (Object.keys(parsed.errors).length) return
    onInvoke(composeToolInvocation(picked, parsed.args, note))
    onClose()
  }

  const handleKey: PaletteKeys = key => {
    if (key === 'Escape') onClose()
    else if (key === 'Enter' && loadTools && (loadError || tools?.length === 0)) retry()
    else if (key === 'ArrowDown') setActive(Math.min(selected + 1, Math.max(flat.length - 1, 0)))
    else if (key === 'ArrowUp') setActive(Math.max(selected - 1, 0))
    else if (key === 'Enter' && flat[selected]) choose(flat[selected]!)
  }
  React.useImperativeHandle(keysRef, () => handleKey)

  let index = -1
  return (
    <div
      ref={dialogRef}
      className="asp-palette"
      data-inline={anchor ? '' : undefined}
      role={anchor ? undefined : 'dialog'}
      onMouseDown={event => { if (anchor) event.preventDefault() }}
      aria-label={anchor ? undefined : picked ? tV3Panel(lang, 'paletteTitle') + ' · ' + picked.name : tV3Panel(lang, 'paletteTitle')}
      data-testid="agent-tool-palette"
      onKeyDown={(event) => {
        if (event.nativeEvent.isComposing || event.keyCode === 229) return
        if (event.defaultPrevented || event.key !== 'Escape') return
        event.stopPropagation()
        if (!picked) onClose()
        else {
          event.preventDefault()
          back()
        }
      }}
    >
      {picked ? (
        <form
          className="asp-palette-form"
          onSubmit={(event) => {
            event.preventDefault()
            submit()
          }}
        >
          <div className="asp-palette-head">
            <button type="button" className="asp-text-btn asp-palette-back" onClick={back}>
              <PanelIcon name="chevron-right" size={12} className="asp-flip" />
              <span>{tV3Panel(lang, 'paletteTitle')}</span>
            </button>
          </div>
          <div className="asp-palette-title">
            <span className="asp-palette-title-icon" aria-hidden="true">
              <PanelIcon name={CATEGORY_ICON[picked.category]} size={16} />
            </span>
            <div className="asp-palette-title-text">
              <h3>{picked.name}</h3>
              <p>{picked.summary}</p>
            </div>
            {picked.effect === 'write' && <span className="asp-pill">{tV3Panel(lang, 'paletteWrite')}</span>}
          </div>
          <div className="asp-palette-fields">
            {fields.map((field, i) => (
              <FieldInput
                key={field.key}
                lang={lang}
                field={field}
                value={values[field.key]}
                error={errors[field.key]}
                autoFocus={i === 0}
                onChange={(value) => setValues((old) => ({ ...old, [field.key]: value }))}
              />
            ))}
            <label className="asp-field" htmlFor="asp-tool-note">
              <span className="asp-field-label">{tV3Panel(lang, 'paletteNote')}</span>
              <textarea
                id="asp-tool-note"
                className="asp-field-input is-multiline"
                rows={2}
                value={note}
                placeholder={tV3Panel(lang, 'paletteHint')}
                autoFocus={fields.length === 0}
                onChange={(event) => setNote(event.target.value)}
              />
            </label>
          </div>
          <div className="asp-palette-actions">
            <span className="asp-palette-footnote" title={picked.toolId}>
              {tV3Panel(lang, 'paletteInvoke', { id: picked.toolId })}
            </span>
            <button type="submit" className="asp-primary-btn" data-testid="agent-tool-run">
              {tV3Panel(lang, 'paletteRun')}
            </button>
          </div>
        </form>
      ) : (
        <>
          {!inline && <div className="asp-palette-search">
            <PanelIcon name="search" size={15} />
            <input
              className="asp-palette-search-input"
              value={query}
              autoFocus
              placeholder={tV3Panel(lang, 'paletteSearch')}
              aria-label={tV3Panel(lang, 'paletteSearch')}
              aria-controls={listId}
              aria-activedescendant={activeId}
              onChange={(event) => setQuery(event.target.value)}
              onKeyDown={event => {
                if (event.nativeEvent.isComposing || event.keyCode === 229 ||
                    !['Escape', 'ArrowDown', 'ArrowUp', 'Enter'].includes(event.key)) return
                event.preventDefault()
                event.stopPropagation()
                if (!event.repeat || event.key !== 'Enter') handleKey(event.key)
              }}
            />
            <button type="button" className="asp-chip-remove" aria-label={tV3Panel(lang, 'paletteClose')} onClick={() => onClose()}>
              <PanelIcon name="xmark" size={11} />
            </button>
          </div>}
          <div className="asp-palette-list" id={listId} role="listbox" aria-label={tV3Panel(lang, 'paletteTitle')} ref={listRef}>
            {!loadTools || loadError || !tools?.length || !flat.length ? (
              <div className="asp-palette-empty" role="status">
                {!loadTools ? tV3Panel(lang, 'paletteWaiting')
                  : loadError ? tV3Panel(lang, 'paletteError')
                  : !tools ? tV3Panel(lang, 'paletteLoading')
                  : !tools.length ? tV3Panel(lang, 'paletteEmpty')
                  : tV3Panel(lang, 'paletteNoMatch', { query })}
                {loadTools && (loadError || tools?.length === 0) && (
                  <button type="button" className="asp-text-btn" onClick={retry}>{tV3Panel(lang, 'paletteRetry')}</button>
                )}
              </div>
            ) : (
              sections.map((section) => (
                <div key={section.category} role="group" aria-label={section.label} className="asp-palette-section">
                  {!inline && <div className="asp-palette-section-label">{section.label}</div>}
                  {section.tools.map((tool) => {
                    index++
                    const i = index
                    return (
                      <button
                        key={tool.toolId}
                        id={listId + '-' + i}
                        type="button"
                        role="option"
                        aria-selected={i === selected}
                        data-index={i}
                        data-tool-id={tool.toolId}
                        className={`asp-palette-row${i === selected ? ' is-active' : ''}`}
                        tabIndex={inline ? -1 : undefined}
                        title={tool.summary}
                        onMouseMove={() => setActive(i)}
                        onClick={() => choose(tool)}
                      >
                        <span className="asp-palette-row-icon" aria-hidden="true">
                          <PanelIcon name={CATEGORY_ICON[tool.category]} size={15} />
                        </span>
                        <span className="asp-palette-row-text">
                          <span className="asp-palette-row-name">{tool.name}</span>
                          <span className="asp-palette-row-summary">{tool.summary}</span>
                        </span>
                        {tool.origin === 'user' && <span className="asp-pill">{tV3Panel(lang, 'paletteUser')}</span>}
                      </button>
                    )
                  })}
                </div>
              ))
            )}
          </div>
          {!inline && onCreateTool && (
            <div className="asp-palette-foot">
              <button type="button" className="asp-text-btn" onClick={onCreateTool}>
                <PanelIcon name="plus" size={13} />
                <span>{tV3Panel(lang, 'paletteManage')}</span>
              </button>
            </div>
          )}
        </>
      )}
    </div>
  )
}
