import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  Check,
  ChevronLeft,
  ChevronRight,
  Paperclip,
  PencilLine,
  Plus,
  Settings,
  X,
} from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import { AI_SKILLS_LABELS } from './strings-ai-skills'
import { useDismissablePopover } from './popover-dismiss'
import './ai-skills.css'

export interface AiSkillsMenuEntry {
  name: string
  description: string
}

export function AiSkillsMenu({
  lang,
  listSkills,
  selected,
  onToggle,
  onAddFile,
  onManage,
}: {
  readonly lang: Lang

  readonly listSkills: () => Promise<readonly AiSkillsMenuEntry[]>
  readonly selected: readonly string[]
  readonly onToggle: (name: string) => void

  readonly onAddFile?: (() => void) | undefined

  readonly onManage?: (() => void) | undefined
}): React.JSX.Element {
  const strings = AI_SKILLS_LABELS[lang]
  const [open, setOpen] = useState(false)
  const [page, setPage] = useState<'root' | 'skills'>('root')
  const [skills, setSkills] = useState<readonly AiSkillsMenuEntry[] | null>(null)
  const [query, setQuery] = useState('')
  const [popStyle, setPopStyle] = useState<React.CSSProperties>({})
  const btnRef = useRef<HTMLButtonElement | null>(null)
  const popRef = useRef<HTMLDivElement | null>(null)
  const searchRef = useRef<HTMLInputElement | null>(null)

  const close = useCallback(() => setOpen(false), [])
  useDismissablePopover(open, close, { inside: () => [btnRef.current, popRef.current] })

  const showSkills = useCallback(() => {
    setPage('skills')
    setQuery('')
    setSkills(null)
    listSkills()
      .then((list) => setSkills(list))
      .catch(() => setSkills([]))
  }, [listSkills])

  const toggle = () => {
    if (!open) {
      const rect = btnRef.current?.getBoundingClientRect()

      if (rect) setPopStyle({ left: rect.left, bottom: window.innerHeight - rect.top + 6 })
      if (onAddFile) setPage('root')
      else showSkills()
    }
    setOpen((v) => !v)
  }

  useEffect(() => {
    if (open && page === 'skills') searchRef.current?.focus()
  }, [open, page])

  const shown = useMemo(() => {
    if (!skills) return null
    const q = query.trim().toLowerCase()
    if (!q) return skills
    return skills.filter(
      (s) => s.name.toLowerCase().includes(q) || s.description.toLowerCase().includes(q),
    )
  }, [skills, query])

  return (
    <div className="ai-plus">
      <button
        ref={btnRef}
        type="button"
        className={`ai-plus-btn${open ? ' open' : ''}${selected.length > 0 ? ' has-skills' : ''}`}
        onClick={toggle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={strings.addTitle}
        data-tip={strings.addTitle}
      >
        <Plus size={14} strokeWidth={1.75} aria-hidden="true" />
      </button>
      {open && (
        <div ref={popRef} className="ai-plus-pop" role="menu" style={popStyle}>
          {page === 'root' ? (
            <>
              <button
                type="button"
                className="ai-plus-item"
                role="menuitem"
                onClick={() => {
                  setOpen(false)
                  onAddFile?.()
                }}
              >
                <ClipIcon />
                <span className="ai-plus-item-text">{strings.addFile}</span>
              </button>
              <div className="ai-plus-sep" />
              <button type="button" className="ai-plus-item" role="menuitem" onClick={showSkills}>
                <PenIcon />
                <span className="ai-plus-item-text">{strings.skills}</span>
                <Chevron />
              </button>
            </>
          ) : (
            <>
              <div className="ai-plus-search-row">
                {onAddFile && (
                  <button
                    type="button"
                    className="ai-plus-back"
                    onClick={() => setPage('root')}
                    aria-label={strings.back}
                    data-tip={strings.back}
                  >
                    <ChevronLeft size={12} strokeWidth={1.75} aria-hidden="true" />
                  </button>
                )}
                <input
                  ref={searchRef}
                  className="ai-plus-search"
                  value={query}
                  placeholder={strings.searchPlaceholder}
                  onChange={(e) => setQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Escape') setOpen(false)
                  }}
                />
              </div>
              <div className="ai-plus-list" role="group" aria-label={strings.skills}>
                {shown && shown.length === 0 && (
                  <div className="ai-plus-empty">
                    {skills?.length ? strings.noMatch : strings.noSkills}
                  </div>
                )}
                {shown?.map((s) => {
                  const on = selected.includes(s.name)
                  return (
                    <button
                      key={s.name}
                      type="button"
                      role="menuitemcheckbox"
                      aria-checked={on}
                      className={`ai-plus-skill${on ? ' on' : ''}`}
                      onClick={() => onToggle(s.name)}
                      title={s.description}
                    >
                      <span className="ai-plus-avatar" aria-hidden>
                        {s.name.slice(0, 1).toUpperCase()}
                      </span>
                      <span className="ai-plus-skill-text">
                        <span className="ai-plus-skill-name">{s.name}</span>
                        <span className="ai-plus-skill-desc">{s.description}</span>
                      </span>
                      {on && (
                        <Check
                          className="ai-plus-check"
                          size={14}
                          strokeWidth={1.75}
                          aria-hidden="true"
                        />
                      )}
                    </button>
                  )
                })}
              </div>
              {onManage && (
                <button
                  type="button"
                  className="ai-plus-item ai-plus-manage"
                  role="menuitem"
                  onClick={() => {
                    setOpen(false)
                    onManage()
                  }}
                >
                  <GearIcon />
                  <span className="ai-plus-item-text">{strings.manage}</span>
                </button>
              )}
            </>
          )}
        </div>
      )}
    </div>
  )
}

export function AiSkillChips({
  lang,
  names,
  onRemove,
}: {
  readonly lang: Lang
  readonly names: readonly string[]
  readonly onRemove?: ((name: string) => void) | undefined
}): React.JSX.Element | null {
  const strings = AI_SKILLS_LABELS[lang]
  if (names.length === 0) return null
  return (
    <div
      className={`ai-skill-chips${onRemove ? '' : ' ai-skill-chips-sent'}`}
      aria-label={strings.attachedTitle}
    >
      {names.map((name) => (
        <span key={name} className="ai-skill-chip" title={name}>
          <PenIcon />
          <span className="ai-skill-chip-name">{name}</span>
          {onRemove && (
            <button
              type="button"
              className="ai-skill-chip-remove"
              onClick={() => onRemove(name)}
              aria-label={strings.removeTitle}
              data-tip={strings.removeTitle}
            >
              <X size={10} strokeWidth={1.75} aria-hidden="true" />
            </button>
          )}
        </span>
      ))}
    </div>
  )
}

function ClipIcon() {
  return <Paperclip size={14} strokeWidth={1.75} aria-hidden="true" />
}

function PenIcon() {
  return <PencilLine size={14} strokeWidth={1.75} aria-hidden="true" />
}

function GearIcon() {
  return <Settings size={14} strokeWidth={1.75} aria-hidden="true" />
}

function Chevron() {
  return (
    <ChevronRight className="ai-plus-chevron" size={10} strokeWidth={1.75} aria-hidden="true" />
  )
}
