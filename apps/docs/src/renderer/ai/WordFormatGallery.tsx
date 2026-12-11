import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type CSSProperties,
  type FormEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type ReactNode,
} from 'react'
import { createPortal } from 'react-dom'
import {
  Dropdown,
  MenuPopover,
  ModalDialog,
  V2Icon,
  type BackgroundDocumentWorkflow,
  type BackgroundWorkflowControls,
} from '@neuprose/ui'
import type { AgentTaskProjection } from '@neuprose/agent-runtime/ui-contracts'
import {
  formatModules,
  formatRuleKeys,
  FORMAT_TEMPLATES,
  paragraphAlignments,
  type FormatRuleKey,
  type FormatRules,
} from '../../shared/format-task'
import {
  parseTemplateDraftResult,
  templateCategories,
  templateDraftPrompt,
  validateWordTemplate,
  type TemplateCategory,
  type TemplateDraftInput,
  type WordTemplate,
} from '../../shared/word-templates'
import { useI18n } from '../i18n/locale'
import { galleryZh, galleryEn, galleryTw } from '../i18n/format-task/gallery'
import type { GalleryFormatReceipt } from './format-task'
import { featuredWordJournals, wordJournalCatalog } from '../../shared/word-journal-catalog'
import './format-gallery.css'

const storageKey = 'neuprose.word.templates.v1'
const storageEvent = 'neuprose-word-templates'
const activeTask = (task?: AgentTaskProjection) =>
  !task || ['queued', 'running', 'waiting', 'fencing'].includes(task.status)
const verifiedReview = (task?: AgentTaskProjection) => {
  const pages = task?.wordReview
  return task?.status === 'completed' && pages?.nativeAuditPassed && pages.total > 0 && pages.reviewed === pages.total
}
const isBuiltin = (template: WordTemplate) => template.origin === 'builtin' || template.origin === 'manuweave'
const errorText = (error: unknown) => (error instanceof Error ? error.message : String(error))
type Labels = typeof galleryZh
type DialogKind = 'create' | 'library' | 'editor' | 'material' | 'public'
type Workflow = {
  name: string
  run?: BackgroundDocumentWorkflow
  task?: AgentTaskProjection
  review?: GalleryFormatReceipt
}
const workflowTimeoutMs = 120_000

function readTemplates(): WordTemplate[] {
  try {
    const items: unknown = JSON.parse(localStorage.getItem(storageKey) ?? '[]')
    return Array.isArray(items)
      ? items.filter((item): item is WordTemplate => validateWordTemplate(item) && !isBuiltin(item))
      : []
  } catch {
    return []
  }
}

function newTemplate(name = ''): WordTemplate {
  return {
    schemaVersion: 1,
    id: crypto.randomUUID(),
    revision: 1,
    name,
    category: 'other',
    origin: 'manual',
    rules: {},
    sources: [],
    notes: [],
  }
}

function copyTemplate(template: WordTemplate, suffix: string): WordTemplate {
  return {
    ...template,
    id: crypto.randomUUID(),
    revision: 1,
    name: template.name.slice(0, 56 - suffix.length) + suffix,
    variant: template.journal ? (template.variant ?? template.name).slice(0, 56 - suffix.length) + suffix : undefined,
    origin: isBuiltin(template) ? 'manual' : template.origin,
  }
}

const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value))
const points = (twips: number | undefined, fallback: number, max: number) =>
  clamp(twips === undefined ? fallback : twips / 20, 0, max)
const number = (value: number) => String(Math.round(value * 100) / 100)

/** Short, data-derived description of a template's executable rules. */
function ruleSummary(template: WordTemplate, labels: Labels) {
  const { rules } = template
  const parts: string[] = []
  if (rules.bodyLine && rules.bodyLineRule === 'exact')
    parts.push(labels.summaryExact.replace('{value}', number(rules.bodyLine / 20)))
  else if (rules.bodyLine) parts.push(labels.summaryMultiple.replace('{value}', number(rules.bodyLine / 240)))
  if (rules.bodyAfter !== undefined) parts.push(labels.summaryAfter.replace('{value}', number(rules.bodyAfter / 20)))
  if (rules.bodyAlign) parts.push(labels[rules.bodyAlign])
  if (rules.lineNumbering === 'continuous') parts.push(labels.summaryLineNumbers)
  return parts.join(' · ')
}

function templateStatus(template: WordTemplate, labels: Labels) {
  return template.coverage
    ? labels[template.coverage === 'unsupported' ? 'coverageUnsupported' :
      template.coverage === 'partial' ? 'coveragePartial' : template.coverage]
    : isBuiltin(template) ? labels.builtin : labels.custom
}

/**
 * Miniature document page drawn from the template's own paragraph rules (line spacing,
 * paragraph and heading spacing, alignment, line numbers). The page is document content:
 * its paper and ink colours are fixed and do not follow the UI theme.
 */
function SamplePage({ template, size = 'tile' }: { template: WordTemplate; size?: 'tile' | 'card' | 'large' }) {
  const { rules, category } = template
  const lineHeight = rules.bodyLine
    ? rules.bodyLineRule === 'exact' ? rules.bodyLine / 20 : (12 * rules.bodyLine) / 240
    : 14
  const style = {
    '--wt-extra': clamp(lineHeight - 12, 0, 30),
    '--wt-after': points(rules.bodyAfter, 4, 24),
    '--wt-h-before': points(rules.headingBefore, 10, 30),
    '--wt-h-after': points(rules.headingAfter, 4, 24),
    '--wt-c-before': points(rules.captionBefore, 4, 24),
  } as CSSProperties
  const paragraph = (lines: number) => (
    <span className="wt-page-p">
      {Array.from({ length: lines }, (_, index) => (
        <i key={index} className={index === lines - 1 ? 'is-last' : undefined} />
      ))}
    </span>
  )
  return (
    <span
      aria-hidden="true"
      data-doc-content
      className={'wt-page wt-page--' + size + ' is-' + category}
      data-align={rules.bodyAlign ?? 'left'}
      data-caption={rules.captionAlign ?? 'center'}
      data-numbers={rules.lineNumbering === 'continuous' || undefined}
      style={style}
    >
      <span className="wt-page-title" />
      {category === 'official' ? <span className="wt-page-rule" /> : <span className="wt-page-subtitle" />}
      <span className="wt-page-heading" />
      {paragraph(4)}
      {paragraph(3)}
      <span className="wt-page-figure" />
      <span className="wt-page-caption" />
      <span className="wt-page-heading" />
      {paragraph(5)}
      {paragraph(4)}
    </span>
  )
}

function Dialog({
  title,
  description,
  close,
  closeLabel,
  size = 'md',
  children,
}: {
  title: string
  description?: string
  close(): void
  closeLabel: string
  size?: 'md' | 'lg' | 'editor' | 'library'
  children: ReactNode
}) {
  const closeRef = useRef(close)
  closeRef.current = close
  useEffect(() => {
    // ModalDialog handles Escape while focus is inside it. When a closed popover leaves focus on
    // the page body, Escape must still dismiss the dialog (the native <dialog> used to do this).
    const onKey = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || event.defaultPrevented) return
      const active = document.activeElement
      if (active && active !== document.body && active !== document.documentElement) return
      event.preventDefault()
      closeRef.current()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])
  return createPortal(
    <ModalDialog
      onClose={close}
      title={title}
      description={description}
      size="auto"
      flush
      showCloseButton
      closeLabel={closeLabel}
      closeOnBackdrop={false}
      className={'word-template-dialog wt-dialog--' + size}
      backdropClassName="word-template-backdrop"
    >
      {children}
    </ModalDialog>,
    document.body,
  )
}

function Alert({ tone, children }: { tone: 'info' | 'error' | 'progress'; children: ReactNode }) {
  return (
    <div className={'wt-alert is-' + tone} role={tone === 'error' ? 'alert' : 'status'}>
      {tone === 'progress' ? (
        <span className="word-format-spinner" aria-hidden="true" />
      ) : (
        <V2Icon name={tone === 'error' ? 'error' : 'info'} size={16} aria-hidden="true" />
      )}
      <span>{children}</span>
    </div>
  )
}

/** Arrow-key navigation across the visible template cards (rows are read from layout). */
function moveInGrid(event: ReactKeyboardEvent<HTMLElement>) {
  const keys = ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End']
  const current = event.target instanceof HTMLElement ? event.target.closest<HTMLElement>('[data-wt-nav]') : null
  if (!current || !keys.includes(event.key) || event.altKey || event.ctrlKey || event.metaKey) return
  const items = [...event.currentTarget.querySelectorAll<HTMLElement>('[data-wt-nav]')]
    .filter(item => item.offsetParent !== null)
  const index = items.indexOf(current)
  if (index < 0) return
  let next: HTMLElement | undefined
  if (event.key === 'Home') next = items[0]
  else if (event.key === 'End') next = items.at(-1)
  else if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
    next = items[index + (event.key === 'ArrowRight' ? 1 : -1)]
  } else {
    const from = current.getBoundingClientRect()
    const down = event.key === 'ArrowDown'
    const rows = items
      .map(item => ({ item, rect: item.getBoundingClientRect() }))
      .filter(({ rect }) => (down ? rect.top > from.top + 4 : rect.top < from.top - 4))
    if (rows.length) {
      const rowTop = down ? Math.min(...rows.map(row => row.rect.top)) : Math.max(...rows.map(row => row.rect.top))
      const center = from.left + from.width / 2
      next = rows
        .filter(row => Math.abs(row.rect.top - rowTop) < 4)
        .sort((a, b) =>
          Math.abs(a.rect.left + a.rect.width / 2 - center) - Math.abs(b.rect.left + b.rect.width / 2 - center))[0]?.item
    }
  }
  event.preventDefault()
  if (next) {
    next.focus()
    next.scrollIntoView({ block: 'nearest' })
  }
}

export function WordTemplateChatResult({ value, onReview }: { value: string; onReview(template: WordTemplate): void }) {
  const { lang } = useI18n()
  const labels = lang === 'zh' ? galleryZh : lang === 'zh-TW' ? galleryTw : galleryEn
  const template = parseTemplateDraftResult(value)
  if (!template) return null
  if (!formatModules(template.rules).length)
    return <p role="status">{[labels.noExecutableRules, ...template.notes, ...(template.gaps ?? []).map(gap => gap.text)].join(' · ')}</p>
  return <button type="button" className="asp-text-btn" onClick={() => onReview(template)}>{labels.reviewDraft}</button>
}

export function WordFormatGallery({
  editable,
  tracked,
  controls,
  slot,
  revealProgress,
  requestedDraft,
  onApplyTemplate,
  onBusy,
}: {
  editable: boolean
  tracked: boolean
  controls?: BackgroundWorkflowControls
  slot: HTMLElement | null
  revealProgress(): void
  requestedDraft?: WordTemplate | undefined
  onApplyTemplate(template: WordTemplate, chatPrompt: string): GalleryFormatReceipt
  onBusy(active: boolean): void
}) {
  const { lang } = useI18n()
  const labels = lang === 'zh' ? galleryZh : lang === 'zh-TW' ? galleryTw : galleryEn
  const [custom, setCustom] = useState(readTemplates)
  const [dialog, setDialog] = useState<DialogKind>()
  const [draft, setDraft] = useState<WordTemplate>()
  const [generatedDraft, setGeneratedDraft] = useState<WordTemplate>()
  const [material, setMaterial] = useState('')
  const [materialTitle, setMaterialTitle] = useState('')
  const [publicQuery, setPublicQuery] = useState('')
  const [notice, setNotice] = useState('')
  const [dialogError, setDialogError] = useState('')
  const [reading, setReading] = useState(false)
  const [filter, setFilter] = useState<TemplateCategory | 'all'>('all')
  const [journalQuery, setJournalQuery] = useState('')
  const [selected, setSelected] = useState<string>()
  const [menu, setMenu] = useState<{
    template: WordTemplate
    anchor: HTMLElement
    point?: { top: number; bottom: number; left: number; right: number }
  }>()
  const dialogRef = useRef(dialog)
  dialogRef.current = dialog
  const [workflow, setWorkflow] = useState<Workflow>()
  const [applied, setApplied] = useState<{ name: string; receipt: GalleryFormatReceipt }>()
  const inFlight = useRef(false)
  const generation = useRef(0)
  const lastChatDraft = useRef<string | undefined>(undefined)
  const busy = Boolean(workflow && activeTask(workflow.task))
  const reload = useCallback(() => setCustom(readTemplates()), [])
  const dismiss = () => {
    setDialog(undefined)
    setDialogError('')
    setMenu(undefined)
  }

  const chatDraft = controls?.wordTemplateDraft
  useEffect(() => {
    if (!requestedDraft) return
    setDraft(readTemplates().find(template => template.id === requestedDraft.id) ?? requestedDraft)
    setDialogError('')
    setDialog('editor')
  }, [requestedDraft])
  useEffect(() => {
    const incoming = parseTemplateDraftResult(chatDraft)
    if (!incoming || lastChatDraft.current === incoming.id) return
    lastChatDraft.current = incoming.id
    if (readTemplates().some(template => template.id === incoming.id)) return
    if (!formatModules(incoming.rules).length) {
      setNotice([labels.noExecutableRules, ...incoming.notes, ...(incoming.gaps ?? []).map(gap => gap.text)].join(' · '))
      return
    }
    setGeneratedDraft(incoming)
    setNotice(labels.draftReady)
  }, [chatDraft, labels.draftReady, labels.noExecutableRules])
  useEffect(() => {
    window.addEventListener('storage', reload)
    window.addEventListener(storageEvent, reload)
    return () => {
      window.removeEventListener('storage', reload)
      window.removeEventListener(storageEvent, reload)
    }
  }, [reload])
  useEffect(() => {
    onBusy(busy)
    return () => onBusy(false)
  }, [busy, onBusy])
  useEffect(
    () => () => {
      generation.current++
    },
    [],
  )

  const run = workflow?.run
  const review = workflow?.review
  const canUndo = !busy && applied?.receipt.canUndo()
  const read = controls?.read
  const stopRun = controls?.stop
  useEffect(() => {
    if (!run || !busy || !stopRun) return
    const timer = setTimeout(() => {
      if (review) setNotice(labels.reviewTimeout)
      else setDialogError(labels.reviewTimeout)
      void stopRun(run).catch(error => setNotice(errorText(error)))
    }, workflowTimeoutMs)
    return () => clearTimeout(timer)
  }, [busy, labels.reviewTimeout, review, run, stopRun])
  useEffect(() => {
    if (!run || !read || !busy) return
    let closed = false
    let timer: ReturnType<typeof setTimeout>
    async function poll() {
      try {
        const task = await read!(run!)
        if (closed) return
        if (task) setWorkflow(current => current?.run?.runId === run!.runId ? { ...current, task } : current)
        if (!activeTask(task)) {
          inFlight.current = false
          if (review) {
            review.endReview()
            setNotice(verifiedReview(task) ? labels.completed : task?.status === 'stopped' ? labels.stopped :
              task?.status === 'completed' ? labels.partial : task?.detail || task?.error || labels.partial)
            return
          }
          const result = parseTemplateDraftResult(task?.detail)
          if (result && !formatModules(result.rules).length) {
            const gaps = [labels.noExecutableRules, ...result.notes].join(' · ')
            setDialogError(gaps)
            setNotice(gaps)
          } else if (result) {
            setGeneratedDraft(result)
            if (dialogRef.current === 'material' || dialogRef.current === 'public') {
              setDraft(result)
              setDialog('editor')
            }
          } else if (task?.status !== 'stopped') {
            setDialogError(task?.detail || task?.error || labels.noDraft)
          }
          return
        }
      } catch (error) {
        if (!closed) setNotice(errorText(error))
      }
      if (!closed) timer = setTimeout(() => void poll(), 1000)
    }
    void poll()
    return () => {
      closed = true
      clearTimeout(timer)
    }
  }, [run, read, busy, review, labels])

  const builtins: WordTemplate[] = (['official', 'research'] as const).map((id) => ({
    schemaVersion: 1,
    id,
    revision: 1,
    name: labels[id],
    category: id,
    origin: 'builtin',
    rules: { ...FORMAT_TEMPLATES[id], pagination: true },
    sources: [],
    notes: [labels[id === 'official' ? 'officialLimits' : 'researchLimits']],
  }))
  const query = journalQuery.normalize('NFKC').trim().toLowerCase()
  const matches = (value: string) => value.normalize('NFKC').toLowerCase().includes(query)
  const journals = new Map(wordJournalCatalog.map(journal => [journal.name.normalize('NFKC').toLowerCase(), journal]))
  for (const template of custom) {
    if (!template.journal) continue
    const key = template.journal.normalize('NFKC').toLowerCase()
    const journal = journals.get(key)
    journals.set(key, journal
      ? { ...journal, variants: [...journal.variants, template] }
      : { name: template.journal, aliases: [], variants: [template] })
  }

  function apply(template: WordTemplate) {
    if (!editable || tracked || busy || inFlight.current || !formatModules(template.rules).length) return
    const name = template.journal && template.variant
      ? template.journal + ' · ' + template.variant : template.name
    try {
      const command = labels.agentFormatCommand.replace('{template}', () => name)
      const receipt = onApplyTemplate(template, command + '\n' + labels.agentFormatInstructions)
      dismiss()
      setWorkflow(undefined)
      setNotice('')
      setApplied({ name, receipt })
    } catch (error) {
      setNotice(errorText(error))
      setDialogError(errorText(error))
    }
  }

  async function reviewPages() {
    if (!applied || !editable || tracked || inFlight.current || !controls?.ready || !controls.documentId) return
    const { receipt, name } = applied
    const ticket = generation.current
    try {
      const { prompt, requestId } = receipt.prepareReview()
      inFlight.current = true
      setNotice('')
      setWorkflow({ name, review: receipt })
      const run = await controls.start(prompt, requestId, name)
      if (generation.current === ticket) setWorkflow({ name, review: receipt, run })
    } catch (error) {
      receipt.endReview()
      if (ticket !== generation.current) return
      inFlight.current = false
      setWorkflow(undefined)
      setNotice(errorText(error))
    }
  }

  async function generate(input: TemplateDraftInput) {
    if (inFlight.current || !controls?.ready) return
    revealProgress()
    const ticket = generation.current
    inFlight.current = true
    setDialogError('')
    setNotice('')
    setDraft(undefined)
    setWorkflow({ name: labels.generating })
    try {
      const run = await controls.start(
        templateDraftPrompt(input),
        crypto.randomUUID(),
        labels.newTemplate + ' · ' + input.title,
      )
      if (ticket === generation.current)
        setWorkflow({ name: labels.generating, run })
    } catch (error) {
      if (ticket !== generation.current) return
      inFlight.current = false
      setWorkflow(undefined)
      setDialogError(errorText(error))
      setNotice(errorText(error))
    }
  }

  async function attach(file?: File) {
    if (!file) return
    setDialogError('')
    setReading(true)
    try {
      const path = window.desktop.getPathForFile(file)
      if (!path) throw new Error(labels.chooseOne)
      const selected = await window.desktop.addAttachmentPaths([path])
      if (
        selected.accepted.length !== 1 ||
        !['docx', 'pdf', 'txt', 'md'].includes(selected.accepted[0]?.ext ?? '')
      )
        throw new Error(labels.chooseOne)
      const attachment = selected.accepted[0]!
      const result = await window.desktop.readAttachment(attachment.path, 0, 24_000)
      if (!result.ok || !result.text?.trim()) throw new Error(result.error || labels.blankMaterial)
      setMaterial(result.text)
      setMaterialTitle(attachment.name.slice(0, 180))
      if ((result.totalChars ?? 0) > result.text.length) setDialogError(labels.truncated)
    } catch (error) {
      setDialogError(errorText(error))
    } finally {
      setReading(false)
    }
  }

  function edit(template: WordTemplate, duplicate: boolean) {
    setMenu(undefined)
    setDialogError('')
    setDraft(duplicate ? copyTemplate(template, labels.copySuffix) : { ...template })
    setDialog('editor')
  }

  function save(event: FormEvent) {
    event.preventDefault()
    if (!draft || isBuiltin(draft)) return
    const existing = readTemplates()
    const old = existing.find((item) => item.id === draft.id)
    if (old && old.revision !== draft.revision) {
      setDialogError(labels.conflict)
      return
    }
    const template = { ...draft, name: draft.name.trim(), revision: old ? old.revision + 1 : 1 }
    if (!validateWordTemplate(template) || !formatModules(template.rules).length) {
      setDialogError(labels.badRules)
      return
    }
    if (!old && existing.some(item => item.name.normalize('NFKC').toLowerCase() ===
      template.name.normalize('NFKC').toLowerCase() && item.variant === template.variant)) {
      setDialogError(labels.duplicateName)
      return
    }
    try {
      localStorage.setItem(
        storageKey,
        JSON.stringify([template, ...existing.filter((item) => item.id !== template.id)]),
      )
      window.dispatchEvent(new Event(storageEvent))
      setNotice(labels.saved)
      if (generatedDraft?.id === draft.id) {
        setGeneratedDraft(undefined)
        if (!busy) setWorkflow(undefined)
      }
      setDraft(undefined)
      dismiss()
    } catch (error) {
      setDialogError(errorText(error))
    }
  }

  function changeRules(rules: FormatRules, key: FormatRuleKey) {
    setDraft(
      (current) =>
        current && {
          ...current,
          rules,
          sources: current.sources.filter((source) => source.rule !== key),
        },
    )
  }

  async function stop() {
    if (!run || !controls) return
    try {
      await controls.stop(run)
    } catch (error) {
      setNotice(errorText(error))
    }
  }

  const openMenu = (template: WordTemplate, anchor: HTMLElement, point?: { top: number; bottom: number; left: number; right: number }) =>
    setMenu({ template, anchor, ...(point ? { point } : {}) })

  function card(
    template: WordTemplate,
    displayName = template.name,
    actionName = displayName,
    layout: 'tile' | 'card' = 'tile',
  ) {
    const status = templateStatus(template, labels)
    const summary = ruleSummary(template, labels)
    const canApply = formatModules(template.rules).length > 0
    const unavailable = !canApply || !editable || tracked || busy
    const reason = !canApply ? '' : tracked ? labels.tracked : !editable ? '' : labels.privacy
    const isCard = layout === 'card'
    return (
      <div
        key={template.id}
        className={isCard ? 'wt-card' : 'word-template-card'}
        data-selected={isCard && selected === template.id ? 'true' : undefined}
        data-unavailable={unavailable || undefined}
        data-tip={isCard ? undefined : displayName}
        data-tip-detail={isCard ? undefined : [status, summary, reason].filter(Boolean).join(' · ')}
        onContextMenu={(event) => {
          event.preventDefault()
          const { clientX: x, clientY: y } = event
          openMenu(template, event.currentTarget.querySelector('button')!, { top: y, bottom: y, left: x, right: x })
        }}
      >
        <button
          type="button"
          className={'word-template-apply' + (isCard ? ' wt-card-main' : '')}
          data-testid={'word-template-' + template.id}
          data-wt-nav={isCard || undefined}
          aria-disabled={unavailable}
          aria-label={actionName}
          aria-describedby="word-format-privacy"
          onFocus={isCard ? () => setSelected(template.id) : undefined}
          onClick={() => {
            if (isCard) setSelected(template.id)
            if (!unavailable) void apply(template)
          }}
          onKeyDown={(event) => {
            if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) {
              event.preventDefault()
              openMenu(template, event.currentTarget)
            }
          }}
        >
          <span className={isCard ? 'wt-card-thumb' : 'word-template-thumbnail'}>
            <SamplePage template={template} size={isCard ? 'card' : 'tile'} />
            {isCard && (
              <span className="wt-card-check" aria-hidden="true">
                <V2Icon name="check" size={12} />
              </span>
            )}
          </span>
          {isCard ? (
            <span className="wt-card-body">
              <strong className="wt-card-name">{displayName}</strong>
              <span className="wt-card-desc">{summary || labels.coverageUnsupported}</span>
              <span className="wt-card-tags">
                {!template.journal && <span className="wt-tag">{labels[template.category]}</span>}
                <span className={'wt-tag' + (canApply ? '' : ' is-muted')}>{status}</span>
              </span>
            </span>
          ) : (
            <span className="word-template-name">{displayName}</span>
          )}
        </button>
        <button
          type="button"
          className="word-template-menu-button"
          aria-label={actionName + ' · ' + labels.actions}
          data-tip={labels.actions}
          aria-haspopup="menu"
          aria-expanded={menu?.template.id === template.id}
          onClick={(event) => openMenu(template, event.currentTarget)}
        >
          <V2Icon name="more" size={14} />
        </button>
      </div>
    )
  }

  const formatNotice = tracked ? labels.tracked : labels.privacy
  const newButton = (
    <button type="button" className="word-template-new" data-tip={labels.newTemplate}
      onClick={() => setDialog('create')}>
      <span className="word-template-tile-icon">
        <V2Icon name="plus" size={16} />
      </span>
      <span className="word-template-name">{labels.newTemplate}</span>
    </button>
  )

  // Library view model: presentation only (filtering, ordering, counts); no data changes.
  const baseTemplates = [...builtins, ...custom.filter(template => !template.journal)]
  const visibleTemplates = baseTemplates.filter(template =>
    (filter === 'all' || template.category === filter) && matches(template.name))
  const readiness = (journal: { variants: WordTemplate[] }) =>
    journal.variants.some(variant => formatModules(variant.rules).length) ? 0 : journal.variants.length ? 1 : 2
  const allJournals = [...journals.values()]
  const visibleJournals = filter === 'all' || filter === 'research'
    ? allJournals
      .filter(journal => [journal.name, ...journal.aliases, ...journal.variants.map(variant => variant.name)].some(matches))
      .map((journal, index) => ({ journal, index, rank: readiness(journal) }))
      .sort((a, b) => a.rank - b.rank || a.index - b.index)
    : []
  const readyJournals = allJournals.filter(journal => readiness(journal) === 0).length
  const libraryTemplates = new Map<string, WordTemplate>(
    [...visibleTemplates, ...visibleJournals.flatMap(({ journal }) => journal.variants)].map(template => [template.id, template]),
  )
  const chosen = selected ? libraryTemplates.get(selected) : undefined
  const chosenReady = Boolean(chosen && formatModules(chosen.rules).length && editable && !tracked && !busy)
  const showTemplates = visibleTemplates.length > 0 || !query
  const empty = !showTemplates && visibleJournals.length === 0
  const counts = Object.fromEntries((['all', ...templateCategories] as const).map(category => [
    category,
    baseTemplates.filter(template => category === 'all' || template.category === category).length +
      (category === 'all' || category === 'research' ? allJournals.length : 0),
  ])) as Record<TemplateCategory | 'all', number>
  const variantLabel = (template: WordTemplate) => {
    const variant = template.variant === 'Initial submission' ? labels.initialSubmission :
      template.variant === 'Revision' ? labels.revision :
      template.variant === 'Publication / final manuscript' ? labels.finalSubmission : template.variant
    return template.origin === 'manuweave' ? variant ?? template.name : template.name
  }
  const journalStatus = (journal: { variants: WordTemplate[] }) =>
    journal.variants.some(variant => formatModules(variant.rules).length)
      ? labels.coveragePartial
      : journal.variants.some(variant => variant.coverage === 'unsupported')
        ? labels.coverageUnsupported
        : journal.variants.length ? labels.otherFormat : labels.catalog

  return (
    <>
      {slot &&
        createPortal(
          <section
            className="word-template-gallery ribbon-group"
            data-ribbon-priority="high"
            data-ribbon-label={labels.format}
            aria-label={labels.format}
            data-testid="word-format-gallery"
          >
            <div className="word-template-row ribbon-group-items">
              {[...builtins, ...(custom[0] ? [custom[0]] : []), ...featuredWordJournals].map(template => card(template))}
              {newButton}
              {generatedDraft && !busy && (
                <button type="button" className="word-template-new is-draft" data-tip={labels.reviewDraft}
                  aria-label={labels.reviewDraft} onClick={() => {
                    setDraft(generatedDraft)
                    setDialog('editor')
                  }}>
                  <span className="word-template-tile-icon">
                    <V2Icon name="pencil" size={15} />
                  </span>
                  <span className="word-template-name">{labels.draftReady}</span>
                </button>
              )}
              <button
                type="button"
                className="word-template-new word-template-more"
                aria-label={labels.library}
                aria-haspopup="dialog"
                data-tip={labels.library}
                onClick={() => {
                  setFilter('all')
                  setJournalQuery('')
                  setSelected(undefined)
                  setDialog('library')
                }}
              >
                <span className="word-template-tile-icon">
                  <V2Icon name="grid" size={16} />
                </span>
                <span className="word-template-name">{labels.moreShort}</span>
              </button>
            </div>
            <div className="ribbon-group-label">{labels.format}</div>
            <span id="word-format-privacy" hidden>{formatNotice}</span>
          </section>,
          slot,
        )}
      {(applied || notice) && (
        <div className="word-format-status" data-testid="word-format-status">
          {applied && <strong>{applied.name}</strong>}
          <div className="word-format-status-row">
            <span role="status" data-word-state={!review ? 'local' : workflow?.task?.status === 'completed' && !verifiedReview(workflow.task) ? 'partial' : workflow?.task?.status ?? 'running'}>
              {applied && labels.nativeApplied.replace('{paragraphs}', String(applied.receipt.changed))
                .replace('{sections}', String(applied.receipt.numberedSections))}
              {applied?.receipt.uncertain ? ' · ' + labels.uncertainCaptions + ': ' + applied.receipt.uncertain : ''}
              {applied?.receipt.placementReview ? ' · ' + labels.placementReview + ': ' + applied.receipt.placementReview : ''}
              {' '}{notice || (review && busy ? labels.reviewing : applied ? labels.notReviewed : '')}
            </span>
            {applied && canUndo && <button type="button" aria-describedby="word-format-undo-scope" onClick={() => {
              try { applied.receipt.undo(); setApplied(undefined); setWorkflow(undefined); setNotice(labels.undone) }
              catch (error) { setNotice(errorText(error)) }
            }}>{labels.undo}{!applied.receipt.changed && !applied.receipt.numberedSections && applied.receipt.undoName() ? ' · ' + applied.receipt.undoName() : ''}</button>}
            {canUndo && <small id="word-format-undo-scope">{labels.undoScope}</small>}
            {applied && !review && !busy && <>
              <button type="button" disabled={!editable || tracked || !controls?.ready || !controls.documentId}
                onClick={() => void reviewPages()}>{labels.reviewAction}</button>
              <small>{controls?.ready && controls.documentId ? labels.reviewDisclosure : labels.reviewUnavailable}</small>
            </>}
            {review && busy && <button type="button" disabled={!run} onClick={() => void stop()}>{labels.stop}</button>}
            {!applied && !busy && <button type="button" onClick={() => setNotice('')}>{labels.dismiss}</button>}
          </div>
        </div>
      )}
      {menu &&
        createPortal(
          <MenuPopover
            open
            anchorEl={menu.anchor}
            anchorRect={menu.point}
            ariaLabel={labels.actions}
            onClose={() => setMenu(undefined)}
            items={[
              {
                label: isBuiltin(menu.template) ? labels.details : labels.edit,
                icon: 'pen',
                onSelect: () => edit(menu.template, false),
              },
              { label: labels.duplicate, icon: 'copy', onSelect: () => edit(menu.template, true) },
            ]}
          />,
          dialogRef.current === 'library'
            ? (document.querySelector('.word-template-dialog') ?? document.body)
            : document.body,
        )}
      {dialog === 'library' && (
        <Dialog title={labels.library} description={labels.librarySubtitle} close={dismiss}
          closeLabel={labels.close} size="library">
          <div className="wt-library">
            <nav className="wt-rail" aria-label={labels.categoryNav}>
              {(['all', ...templateCategories] as const).map((category) => (
                <button
                  key={category}
                  type="button"
                  className="wt-rail-item"
                  aria-pressed={filter === category}
                  onClick={() => setFilter(category)}
                >
                  <span>{labels[category]}</span>
                  <span className="wt-rail-count">{counts[category]}</span>
                </button>
              ))}
            </nav>
            <div className="wt-library-main">
              <div className="wt-toolbar">
                <label className="wt-search">
                  <V2Icon name="search" size={15} aria-hidden="true" />
                  <input
                    type="search"
                    autoFocus
                    aria-label={labels.searchJournals}
                    placeholder={labels.searchJournals}
                    value={journalQuery}
                    onChange={event => setJournalQuery(event.target.value)}
                  />
                </label>
              </div>
              <div className="wt-scroll" onKeyDown={moveInGrid}>
                {showTemplates && (
                  <section className="wt-section" aria-labelledby="wt-section-templates">
                    <h3 id="wt-section-templates" className="wt-section-title">
                      {labels.templatesTitle}
                      <span className="wt-section-count">{visibleTemplates.length}</span>
                    </h3>
                    <div className="wt-grid">
                      {visibleTemplates.map(template => card(template, template.name, template.name, 'card'))}
                      <button type="button" className="wt-card-new" data-wt-nav onClick={() => setDialog('create')}>
                        <span className="wt-card-new-icon"><V2Icon name="plus" size={18} /></span>
                        <strong>{labels.newTemplate}</strong>
                        <span>{labels.createHint}</span>
                      </button>
                    </div>
                  </section>
                )}
                {visibleJournals.length > 0 && (
                  <section className="wt-section" aria-labelledby="wt-section-journals">
                    <h3 id="wt-section-journals" className="wt-section-title">
                      {labels.journalsTitle}
                      <span className="wt-section-count">{visibleJournals.length}</span>
                    </h3>
                    <p className="wt-section-desc">
                      {labels.journalsSummary
                        .replace('{total}', String(allJournals.length))
                        .replace('{ready}', String(readyJournals))}
                    </p>
                    <div className="wt-journals">
                      {visibleJournals.map(({ journal, rank }) => (
                        <details key={journal.name} className="wt-journal" data-testid="word-template-journal"
                          data-rank={rank}>
                          <summary>
                            <V2Icon name="chevron-right" size={13} className="wt-journal-chevron" aria-hidden="true" />
                            <span className="wt-journal-name">{journal.name}</span>
                            {journal.variants.length > 1 && (
                              <span className="wt-journal-meta">
                                {labels.variantCount.replace('{count}', String(journal.variants.length))}
                              </span>
                            )}
                            <span className={'wt-tag' + (rank === 0 ? ' is-ready' : ' is-muted')}>{journalStatus(journal)}</span>
                          </summary>
                          {journal.variants.length ? (
                            <div className="wt-grid wt-grid--nested">
                              {journal.variants.map(template => {
                                const label = variantLabel(template)
                                return card(template, label, `${journal.name} · ${label}`, 'card')
                              })}
                            </div>
                          ) : (
                            <p className="wt-journal-empty">
                              {labels.catalogDescription} {journal.listedUrl && <code>{journal.listedUrl}</code>}
                            </p>
                          )}
                        </details>
                      ))}
                    </div>
                  </section>
                )}
                {empty && (
                  <div className="wt-empty">
                    <span className="wt-empty-icon"><V2Icon name="search" size={22} /></span>
                    <strong>{labels.noResults}</strong>
                    <p>{labels.noResultsHint}</p>
                    <div className="wt-empty-actions">
                      <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={() => setJournalQuery('')}>
                        {labels.clearSearch}
                      </button>
                      <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={() => setDialog('create')}>
                        {labels.newTemplate}
                      </button>
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
          <footer className="wt-footer">
            <p className="wt-footer-note">
              <V2Icon name="info" size={14} aria-hidden="true" />
              <span>{formatNotice}</span>
            </p>
            <button type="button" className="as-v2-btn" onClick={dismiss}>{labels.cancel}</button>
            <button type="button" className="as-v2-btn is-primary" disabled={!chosenReady}
              onClick={() => chosen && apply(chosen)}>
              {labels.apply}
            </button>
          </footer>
        </Dialog>
      )}
      {dialog === 'create' && (
        <Dialog title={labels.newTemplate} description={labels.createHint} close={dismiss} closeLabel={labels.close}>
          <div className="wt-body">
            <div className="word-template-methods">
              {([
                ['manual', 'pencil', labels.manual, labels.manualHint],
                ['material', 'file-text', labels.material, labels.materialHint],
                ['public', 'search', labels.public, labels.publicHint],
              ] as const).map(([kind, icon, title, hint]) => (
                <button
                  key={kind}
                  type="button"
                  className="wt-method"
                  onClick={() => {
                    if (kind === 'manual') return edit(newTemplate(), false)
                    setDialogError('')
                    setDialog(kind)
                  }}
                >
                  <span className="wt-method-icon"><V2Icon name={icon} size={18} /></span>
                  <span className="wt-method-copy">
                    <strong>{title}</strong>
                    <small>{hint}</small>
                  </span>
                  <V2Icon name="chevron-right" size={14} className="wt-method-chevron" aria-hidden="true" />
                </button>
              ))}
            </div>
          </div>
        </Dialog>
      )}
      {(dialog === 'material' || dialog === 'public') && (
        <Dialog title={labels[dialog]} description={labels[dialog === 'material' ? 'materialHint' : 'publicHint']}
          close={dismiss} closeLabel={labels.close} size="lg">
          <form
            className="wt-form"
            onSubmit={(event) => {
              event.preventDefault()
              const text = (dialog === 'material' ? material : publicQuery).trim()
              if (text)
                void generate({
                  mode: dialog,
                  title:
                    dialog === 'material' ? materialTitle || labels.pasted : text.slice(0, 140),
                  text,
                })
            }}
          >
            <div className="wt-body">
              {dialog === 'material' ? (
                <>
                  <div className="wt-upload-row">
                    <label className="word-template-upload" data-disabled={reading || busy || undefined}>
                      {reading ? <span className="word-format-spinner" aria-hidden="true" /> : <V2Icon name="upload" size={15} />}
                      <span>{labels.attach}</span>
                      <input
                        type="file"
                        accept=".docx,.pdf,.txt,.md"
                        disabled={reading || busy}
                        onChange={(event) => {
                          const file = event.currentTarget.files?.[0]
                          event.currentTarget.value = ''
                          void attach(file)
                        }}
                      />
                    </label>
                    {materialTitle && (
                      <span className="word-template-file">
                        <V2Icon name="file" size={14} aria-hidden="true" />
                        {materialTitle}
                      </span>
                    )}
                  </div>
                  <label className="wt-field">
                    <span className="wt-field-label">{labels.materialText}</span>
                    <textarea
                      rows={7}
                      maxLength={24_000}
                      value={material}
                      onChange={(event) => {
                        setMaterial(event.target.value)
                        setMaterialTitle('')
                      }}
                      readOnly={busy}
                      required
                    />
                  </label>
                  <p className="wt-hint">{labels.materialPrivacy}</p>
                </>
              ) : (
                <>
                  <label className="wt-field">
                    <span className="wt-field-label">{labels.searchTarget}</span>
                    <textarea
                      rows={3}
                      maxLength={500}
                      value={publicQuery}
                      onChange={(event) => setPublicQuery(event.target.value)}
                      placeholder={labels.searchExample}
                      readOnly={busy}
                      required
                    />
                  </label>
                  <p className="wt-hint">{labels.publicPrivacy}</p>
                </>
              )}
              {dialogError ? (
                <Alert tone="error">{dialogError}</Alert>
              ) : busy ? (
                <div className="wt-draft-skeleton">
                  <Alert tone="progress">{labels.generating}</Alert>
                  <div className="wt-skeleton-card" aria-hidden="true">
                    <span className="wt-skeleton wt-skeleton-page" />
                    <span className="wt-skeleton-lines">
                      <span className="wt-skeleton" />
                      <span className="wt-skeleton" />
                      <span className="wt-skeleton is-short" />
                    </span>
                  </div>
                </div>
              ) : null}
            </div>
            <footer className="wt-footer">
              <div className="wt-footer-leading">
                <button type="button" className="as-v2-btn is-ghost" onClick={() => setDialog('create')}>
                  <V2Icon name="chevron-left" size={14} aria-hidden="true" />
                  {labels.back}
                </button>
              </div>
              <button type="button" className="as-v2-btn" onClick={() => edit(newTemplate(), false)}>
                {labels.manual}
              </button>
              {busy && run && (
                <button type="button" className="as-v2-btn" onClick={() => void stop()}>
                  {labels.stop}
                </button>
              )}
              <button
                className="as-v2-btn is-primary"
                type="submit"
                disabled={busy || reading || !controls?.ready}
              >
                {labels.generate}
              </button>
            </footer>
          </form>
        </Dialog>
      )}
      {dialog === 'editor' && draft && (
        <Dialog title={isBuiltin(draft) ? labels.details : labels.edit} close={dismiss}
          closeLabel={labels.close} size="editor">
          <form className="wt-form" onSubmit={save}>
            <div className="wt-body">
            <div className="word-template-editor">
              <div>
                <fieldset disabled={isBuiltin(draft)}>
                  <label>
                    {labels.name}
                    <input
                      value={draft.name}
                      maxLength={56}
                      required
                      onChange={(event) => setDraft({ ...draft, name: event.target.value })}
                    />
                  </label>
                  <label>
                    {labels.journalName}
                    <input value={draft.journal ?? ''} maxLength={180}
                      onChange={event => setDraft({ ...draft, journal: event.target.value || undefined })} />
                  </label>
                  {draft.journal && <label>
                    {labels.manuscriptVariant}
                    <input value={draft.variant ?? ''} maxLength={56}
                      onChange={event => setDraft({ ...draft, variant: event.target.value || undefined })} />
                  </label>}
                  <label>
                    {labels.category}
                    <Dropdown<TemplateCategory>
                      value={draft.category}
                      ariaLabel={labels.category}
                      options={templateCategories.map((category) => ({
                        value: category,
                        label: labels[category],
                      }))}
                      onPick={(category) => setDraft({ ...draft, category })}
                    />
                  </label>
                  <label>
                    {labels.bodyLine}
                    <Dropdown<'exact' | 'auto' | ''>
                      value={draft.rules.bodyLineRule ?? ''}
                      ariaLabel={labels.bodyLine}
                      options={[
                        { value: '', label: labels.inherit },
                        { value: 'exact', label: labels.exact },
                        { value: 'auto', label: labels.multiple },
                      ]}
                      onPick={(mode) => {
                        // Re-picking the current mode must not reset the typed value.
                        if (mode === (draft.rules.bodyLineRule ?? '')) return
                        const { bodyLine: _line, bodyLineRule: _mode, ...rest } = draft.rules
                        changeRules(
                          mode
                            ? {
                                ...rest,
                                bodyLine: mode === 'exact' ? 560 : 360,
                                bodyLineRule: mode,
                              }
                            : rest,
                          'bodyLine',
                        )
                      }}
                    />
                  </label>
                  {draft.rules.bodyLineRule && (
                    <label>
                      {draft.rules.bodyLineRule === 'exact' ? labels.points : labels.multiple}
                      <input
                        type="number"
                        key={draft.id + draft.rules.bodyLineRule}
                        required
                        step="any"
                        min={draft.rules.bodyLineRule === 'exact' ? 1 : 0.5}
                        max={draft.rules.bodyLineRule === 'exact' ? 144 : 4}
                        defaultValue={
                          (draft.rules.bodyLine ?? 0) /
                          (draft.rules.bodyLineRule === 'exact' ? 20 : 240)
                        }
                        onChange={(event) =>
                          changeRules(
                            {
                              ...draft.rules,
                              bodyLine: Math.round(
                                event.target.valueAsNumber *
                                  (draft.rules.bodyLineRule === 'exact' ? 20 : 240),
                              ),
                            },
                            'bodyLine',
                          )
                        }
                      />
                    </label>
                  )}
                  {(['bodyAlign', 'captionAlign'] as const).map((key) => (
                    <label key={key}>
                      {labels[key]}
                      <Dropdown
                        value={draft.rules[key] ?? ''}
                        ariaLabel={labels[key]}
                        options={[
                          { value: '', label: labels.inherit },
                          ...paragraphAlignments.map((value) => ({ value, label: labels[value] })),
                        ]}
                        onPick={(picked) => {
                          if (picked === (draft.rules[key] ?? '')) return
                          const { [key]: _old, ...rest } = draft.rules
                          const value = paragraphAlignments.find((alignment) => alignment === picked)
                          changeRules(value ? { ...rest, [key]: value } : rest, key)
                        }}
                      />
                    </label>
                  ))}
                  {(['bodyAfter', 'headingBefore', 'headingAfter', 'captionBefore', 'captionAfter'] as const).map((key) => (
                    <label key={key}>
                      {labels[key]}
                      <input
                        type="number"
                        min={0}
                        max={144}
                        step="any"
                        placeholder={labels.inherit}
                        value={draft.rules[key] === undefined ? '' : draft.rules[key]! / 20}
                        onChange={(event) => {
                          const { [key]: _old, ...rest } = draft.rules
                          changeRules(
                            event.target.value
                              ? { ...rest, [key]: Math.round(event.target.valueAsNumber * 20) }
                              : rest,
                            key,
                          )
                        }}
                      />
                    </label>
                  ))}
                  {(['captionKeepWithObject', 'pagination'] as const).map((key) => (
                    <label key={key} className="word-template-checkbox">
                      <input
                        type="checkbox"
                        checked={Boolean(draft.rules[key])}
                        onChange={(event) => {
                          const { [key]: _old, ...rest } = draft.rules
                          changeRules(event.target.checked ? { ...rest, [key]: true } : rest, key)
                        }}
                      />
                      {labels[key]}
                    </label>
                  ))}
                  <label className="word-template-checkbox">
                    <input type="checkbox" checked={draft.rules.lineNumbering === 'continuous'}
                      onChange={(event) => {
                        const { lineNumbering: _old, ...rest } = draft.rules
                        changeRules(event.target.checked ? { ...rest, lineNumbering: 'continuous' } : rest, 'lineNumbering')
                      }} />
                    {labels.lineNumbering}
                  </label>
                </fieldset>
              </div>
              <aside className="word-template-preview">
                <span className="wt-preview-label">{labels.sample}</span>
                <SamplePage template={draft} size="large" />
                <small>
                  {labels.version} {draft.revision} · {labels[draft.origin]}
                </small>
              </aside>
            </div>
            <div className="wt-notes">
              <V2Icon name="info" size={15} aria-hidden="true" />
              <div>
                <p>{labels.scope}</p>
                <p>{labels.unsupported}</p>
              </div>
            </div>
            {(draft.sources.length > 0 || draft.notes.length > 0 || Boolean(draft.gaps?.length)) && (
              <section className="word-template-evidence">
                <h3>
                  <V2Icon name="book" size={16} aria-hidden="true" />
                  {labels.evidence}
                </h3>
                {draft.sources.map((source) => (
                  <article key={source.rule}>
                    <strong>
                      {labels[source.rule]} · {source.title}
                    </strong>
                    {source.url && <code>{source.url}</code>}
                    {(source.location || source.date || source.page) && (
                      <small>{[source.page && `PDF ${labels.pageLabel} ${source.page}`, source.location, source.date].filter(Boolean).join(' · ')}</small>
                    )}
                    <blockquote>{source.quote}</blockquote>
                  </article>
                ))}
                {draft.notes.length > 0 && (
                  <ul>
                    {draft.notes.map((note, index) => (
                      <li key={index}>{note}</li>
                    ))}
                  </ul>
                )}
                {draft.gaps?.map((gap, index) => (
                  <article key={index}>
                    <strong>{labels[gap.kind === 'unsupported' ? 'unsupportedClause' : gap.kind]}</strong>
                    <p>{gap.text}</p>
                    {gap.quote && gap.quote !== gap.text && <p>{gap.quote}</p>}
                    {(gap.location || gap.page) && <small>{gap.location || `PDF ${labels.pageLabel} ${gap.page}`}</small>}
                  </article>
                ))}
              </section>
            )}
            {dialogError && <Alert tone="error">{dialogError}</Alert>}
            </div>
            <footer className="wt-footer">
              <button type="button" className="as-v2-btn" onClick={dismiss}>
                {labels.cancel}
              </button>
              {isBuiltin(draft) ? (
                <button
                  className="as-v2-btn is-primary"
                  type="button"
                  onClick={() => edit(draft, true)}
                >
                  {labels.duplicate}
                </button>
              ) : (
                <button className="as-v2-btn is-primary" type="submit">
                  {labels.save}
                </button>
              )}
            </footer>
          </form>
        </Dialog>
      )}
    </>
  )
}
