import { onExtensionChanges } from './extension-changes'
import React, { useEffect, useMemo, useRef, useState } from 'react'
import type { AgentToolCategory, AgentToolPaletteEntry } from '../../../../packages/agent-runtime/src/ui-contracts'
import { PanelIcon, type PanelIconName } from './panel-icons'
import {
  composeToolInvocation,
  ENUM_LABELS,
  groupTools,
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

export interface AiV3ToolPaletteProps {
  readonly documentKind: DocumentKind | 'workspace'
  readonly loadTools: () => Promise<readonly AgentToolPaletteEntry[]>

  readonly onInvoke: (text: string) => void
  readonly onClose: (restoreQuery?: string) => void
  readonly onCreateTool?: (() => void) | undefined
  readonly initialQuery?: string
}

function FieldInput({
  field,
  value,
  error,
  onChange,
  autoFocus,
}: {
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
      {field.required && <span className="asp-field-required"> 必填</span>}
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
                  { value: '', label: '默认（当前选区）' },
                  { value: 'selection', label: '当前选区' },
                  { value: 'document', label: '整篇文档' },
                ]
              : [
                  { value: '', label: field.required ? '请选择' : '默认' },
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
          placeholder={field.kind === 'json' ? 'JSON，例如 {"scope":"selection"}' : field.description}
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
  documentKind,
  loadTools,
  onInvoke,
  onClose,
  onCreateTool,
  initialQuery = '',
}: AiV3ToolPaletteProps): React.JSX.Element {
  const [tools, setTools] = useState<readonly AgentToolPaletteEntry[] | null>(null)
  const [loadError, setLoadError] = useState(false)
  const [query, setQuery] = useState(initialQuery)
  const [active, setActive] = useState(0)
  const [picked, setPicked] = useState<AgentToolPaletteEntry | null>(null)
  const [values, setValues] = useState<Record<string, string | boolean>>({})
  const [note, setNote] = useState('')
  const [errors, setErrors] = useState<Record<string, string>>({})
  const listRef = useRef<HTMLDivElement>(null)
  const searchRef = useRef<HTMLInputElement>(null)

  useEffect(() => {
    let alive = true
    let generation = 0
    const refresh = () => {
      const version = ++generation
      return loadTools()
      .then((list) => { if (alive && version === generation) { setTools(list); setLoadError(false) } })
      .catch(() => alive && version === generation && setLoadError(true))
    }
    void refresh()
    const off = onExtensionChanges(() => void refresh())
    return () => {
      off?.()
      alive = false
    }
  }, [loadTools])

  const sections = useMemo(() => groupTools(tools ?? [], documentKind, query), [tools, documentKind, query])
  const flat = useMemo(() => sections.flatMap((section) => section.tools), [sections])
  const fields = useMemo(() => toolFields(picked?.inputSchema), [picked])

  useEffect(() => setActive(0), [query])
  useEffect(() => {
    listRef.current?.querySelector<HTMLElement>(`[data-index="${active}"]`)?.scrollIntoView({ block: 'nearest' })
  }, [active])

  const choose = (tool: AgentToolPaletteEntry) => {
    setPicked(tool)
    setValues({})
    setErrors({})
    setNote('')
  }

  const submit = () => {
    if (!picked) return
    const parsed = parseToolArgs(fields, values)
    setErrors(parsed.errors)
    if (Object.keys(parsed.errors).length) return
    onInvoke(composeToolInvocation(picked, parsed.args, note))
    onClose()
  }

  const onListKey = (event: React.KeyboardEvent) => {
    if (event.key === 'Escape') {
      event.preventDefault()
      onClose(query)
    } else if (event.key === 'ArrowDown') {
      event.preventDefault()
      setActive((i) => Math.min(i + 1, Math.max(flat.length - 1, 0)))
    } else if (event.key === 'ArrowUp') {
      event.preventDefault()
      setActive((i) => Math.max(i - 1, 0))
    } else if (event.key === 'Enter' && !event.nativeEvent.isComposing && flat[active]) {
      event.preventDefault()
      choose(flat[active]!)
    }
  }

  let index = -1
  return (
    <div
      className="asp-palette"
      role="dialog"
      aria-label={picked ? `快捷工具：${picked.name}` : '快捷工具'}
      data-testid="agent-tool-palette"
      onKeyDown={(event) => {
        if (picked && event.key === 'Escape') {
          event.preventDefault()
          setPicked(null)
          requestAnimationFrame(() => searchRef.current?.focus())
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
            <button type="button" className="asp-text-btn asp-palette-back" onClick={() => setPicked(null)}>
              <PanelIcon name="chevron-right" size={12} className="asp-flip" />
              <span>快捷工具</span>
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
            {picked.effect === 'write' && <span className="asp-pill">会修改</span>}
          </div>
          <div className="asp-palette-fields">
            {fields.map((field, i) => (
              <FieldInput
                key={field.key}
                field={field}
                value={values[field.key]}
                error={errors[field.key]}
                autoFocus={i === 0}
                onChange={(value) => setValues((old) => ({ ...old, [field.key]: value }))}
              />
            ))}
            <label className="asp-field" htmlFor="asp-tool-note">
              <span className="asp-field-label">补充说明</span>
              <textarea
                id="asp-tool-note"
                className="asp-field-input is-multiline"
                rows={2}
                value={note}
                placeholder="可选：告诉 Agent 范围、要求或参数的含义"
                autoFocus={fields.length === 0}
                onChange={(event) => setNote(event.target.value)}
              />
            </label>
          </div>
          <div className="asp-palette-actions">
            <span className="asp-palette-footnote" title={picked.toolId}>
              由 Agent 调用 {picked.toolId}
            </span>
            <button type="submit" className="asp-primary-btn" data-testid="agent-tool-run">
              交给 Agent
            </button>
          </div>
        </form>
      ) : (
        <>
          <div className="asp-palette-search">
            <PanelIcon name="search" size={15} />
            <input
              ref={searchRef}
              className="asp-palette-search-input"
              value={query}
              autoFocus
              placeholder="搜索工具"
              aria-label="搜索工具"
              aria-controls="asp-palette-list"
              aria-activedescendant={flat[active] ? `asp-tool-${flat[active]!.toolId}` : undefined}
              onChange={(event) => setQuery(event.target.value)}
              onKeyDown={onListKey}
            />
            <button type="button" className="asp-chip-remove" aria-label="关闭快捷工具" onClick={() => onClose()}>
              <PanelIcon name="xmark" size={11} />
            </button>
          </div>
          <div className="asp-palette-list" id="asp-palette-list" role="listbox" ref={listRef}>
            {loadError ? (
              <div className="asp-palette-empty">工具列表暂时无法读取，请稍后再试。</div>
            ) : !tools ? (
              <div className="asp-palette-empty">正在读取工具…</div>
            ) : flat.length === 0 ? (
              <div className="asp-palette-empty">没有找到“{query}”相关的工具。</div>
            ) : (
              sections.map((section) => (
                <div key={section.category} role="group" aria-label={section.label} className="asp-palette-section">
                  <div className="asp-palette-section-label">{section.label}</div>
                  {section.tools.map((tool) => {
                    index++
                    const i = index
                    return (
                      <button
                        key={tool.toolId}
                        id={`asp-tool-${tool.toolId}`}
                        type="button"
                        role="option"
                        aria-selected={i === active}
                        data-index={i}
                        data-tool-id={tool.toolId}
                        className={`asp-palette-row${i === active ? ' is-active' : ''}`}
                        onMouseEnter={() => setActive(i)}
                        onClick={() => choose(tool)}
                      >
                        <span className="asp-palette-row-icon" aria-hidden="true">
                          <PanelIcon name={CATEGORY_ICON[tool.category]} size={15} />
                        </span>
                        <span className="asp-palette-row-text">
                          <span className="asp-palette-row-name">{tool.name}</span>
                          <span className="asp-palette-row-summary">{tool.summary}</span>
                        </span>
                        {tool.origin === 'user' && <span className="asp-pill">自建</span>}
                      </button>
                    )
                  })}
                </div>
              ))
            )}
          </div>
          {onCreateTool && (
            <div className="asp-palette-foot">
              <button type="button" className="asp-text-btn" onClick={onCreateTool}>
                <PanelIcon name="plus" size={13} />
                <span>新建或管理工具…</span>
              </button>
            </div>
          )}
        </>
      )}
    </div>
  )
}
