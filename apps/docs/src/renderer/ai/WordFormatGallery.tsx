import { useCallback, useEffect, useRef, useState, type FormEvent, type ReactNode } from 'react'
import { createPortal } from 'react-dom'
import { BookOpen, ChevronDown, FileText, Globe, MoreHorizontal, Pencil, Plus } from 'lucide-react'
import {
  Dropdown,
  MenuPopover,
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
import { featuredWordJournals, wordJournalCatalog } from '../../shared/word-journal-catalog'
import './format-gallery.css'

const storageKey = 'neuprose.word.templates.v1'
const storageEvent = 'neuprose-word-templates'
const activeTask = (task?: AgentTaskProjection) =>
  !task || ['queued', 'running', 'waiting', 'fencing'].includes(task.status)
const isBuiltin = (template: WordTemplate) => template.origin === 'builtin' || template.origin === 'manuweave'
const errorText = (error: unknown) => (error instanceof Error ? error.message : String(error))
type Labels = typeof galleryZh
type DialogKind = 'create' | 'library' | 'editor' | 'material' | 'public'
type Workflow = {
  name: string
  run?: BackgroundDocumentWorkflow
  task?: AgentTaskProjection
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

function SamplePage({ template, large = false }: { template: WordTemplate; large?: boolean }) {
  const { rules, category } = template
  const line = rules.bodyLine
  const density = line
    ? Math.min(12, Math.max(4, rules.bodyLineRule === 'exact' ? line / 65 : line / 55))
    : 5
  const after = rules.bodyAfter === undefined ? 1 : Math.min(5, rules.bodyAfter / 35)
  return (
    <span
      aria-hidden="true"
      className={'word-template-sample is-' + category + (large ? ' is-large' : '')}
      style={
        {
          '--sample-leading': density + 'px',
          '--sample-after': after + 'px',
        } as React.CSSProperties
      }
    >
      <i className="word-template-sample-title" />
      <i />
      <i />
      <i />
      <i className="word-template-sample-subtitle" />
      <i />
      <i />
    </span>
  )
}

function Dialog({ title, close, children }: { title: string; close(): void; children: ReactNode }) {
  const ref = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const element = ref.current
    element?.showModal()
    return () => element?.close()
  }, [])
  return createPortal(
    <dialog
      ref={ref}
      className="word-template-dialog"
      aria-labelledby="word-template-dialog-title"
      onCancel={(event) => {
        event.preventDefault()
        close()
      }}
    >
      <header>
        <h2 id="word-template-dialog-title">{title}</h2>
        <button type="button" onClick={close} aria-label="Close / 关闭">
          ×
        </button>
      </header>
      {children}
    </dialog>,
    document.body,
  )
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
  onSelectTemplate,
  onBusy,
}: {
  editable: boolean
  tracked: boolean
  controls?: BackgroundWorkflowControls
  slot: HTMLElement | null
  revealProgress(): void
  requestedDraft?: WordTemplate | undefined
  onSelectTemplate(template: WordTemplate, command: string, instructions: string): void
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
  const [menu, setMenu] = useState<{
    template: WordTemplate
    anchor: HTMLElement
    point?: { top: number; bottom: number; left: number; right: number }
  }>()
  const dialogRef = useRef(dialog)
  dialogRef.current = dialog
  const [workflow, setWorkflow] = useState<Workflow>()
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
  const read = controls?.read
  const stopRun = controls?.stop
  useEffect(() => {
    if (!run || !busy || !stopRun) return
    const timer = setTimeout(() => {
      setDialogError(labels.reviewTimeout)
      void stopRun(run).catch(error => setNotice(errorText(error)))
    }, workflowTimeoutMs)
    return () => clearTimeout(timer)
  }, [busy, labels.reviewTimeout, run, stopRun])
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
  }, [run, read, busy, labels.noDraft, labels.noExecutableRules])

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
    if (!editable || tracked || busy || !formatModules(template.rules).length) return
    dismiss()
    const name = template.journal && template.variant
      ? template.journal + ' · ' + template.variant : template.name
    onSelectTemplate(template, labels.agentFormatCommand.replace('{template}', () => name),
      labels.agentFormatInstructions)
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

  function card(template: WordTemplate, displayName = template.name, actionName = displayName) {
    const status = template.coverage
      ? labels[template.coverage === 'unsupported' ? 'coverageUnsupported' :
        template.coverage === 'partial' ? 'coveragePartial' : template.coverage]
      : isBuiltin(template) ? labels.builtin : labels.custom
    const canApply = formatModules(template.rules).length > 0
    const unavailable = !canApply || !editable || tracked || busy
    return (
      <div
        key={template.id}
        className="word-template-card"
        onContextMenu={(event) => {
          event.preventDefault()
          const { clientX: x, clientY: y } = event
          setMenu({
            template,
            anchor: event.currentTarget.querySelector('button')!,
            point: { top: y, bottom: y, left: x, right: x },
          })
        }}
      >
        <button
          type="button"
          className="word-template-apply"
          data-testid={'word-template-' + template.id}
          aria-disabled={unavailable}
          aria-label={actionName}
          aria-describedby="word-format-privacy"
          title={!canApply ? status : tracked ? labels.tracked : labels.privacy}
          onClick={() => {
            if (!unavailable) void apply(template)
          }}
          onKeyDown={(event) => {
            if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) {
              event.preventDefault()
              setMenu({ template, anchor: event.currentTarget })
            }
          }}
        >
          <span className="word-template-thumbnail">
            <SamplePage template={template} />
          </span>
          <strong>{displayName}</strong>
          <small>{status}</small>
        </button>
        <button
          type="button"
          className="word-template-menu-button"
          aria-label={actionName + ' · ' + labels.actions}
          aria-haspopup="menu"
          aria-expanded={menu?.template.id === template.id}
          onClick={(event) => setMenu({ template, anchor: event.currentTarget })}
        >
          <MoreHorizontal size={16} />
        </button>
      </div>
    )
  }

  const formatNotice = tracked ? labels.tracked : labels.privacy
  const newButton = (
    <button type="button" className="word-template-new" onClick={() => setDialog('create')}>
      <span>
        <Plus size={19} />
      </span>
      <strong>{labels.newTemplate}</strong>
    </button>
  )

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
            <div className="word-template-row">
              {[...builtins, ...(custom[0] ? [custom[0]] : []), ...featuredWordJournals].map(template => card(template))}
              {newButton}
              {generatedDraft && !busy && (
                <button type="button" className="word-template-more" title={labels.reviewDraft}
                  aria-label={labels.reviewDraft} onClick={() => {
                    setDraft(generatedDraft)
                    setDialog('editor')
                  }}>
                  <Pencil size={17} />
                </button>
              )}
              <button
                type="button"
                className="word-template-more"
                aria-label={labels.library}
                title={labels.library}
                onClick={() => {
                  setFilter('all')
                  setJournalQuery('')
                  setDialog('library')
                }}
              >
                <ChevronDown size={17} />
              </button>
            </div>
            <div className="ribbon-group-label">{labels.format}</div>
            <span className="sr-only" role="status">{notice}</span>
            <span id="word-format-privacy" hidden>{formatNotice}</span>
          </section>,
          slot,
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
        <Dialog title={labels.library} close={dismiss}>
          <label>
            {labels.searchJournals}
            <input type="search" value={journalQuery} onChange={event => setJournalQuery(event.target.value)} />
          </label>
          <div className="word-template-filter">
            {(['all', ...templateCategories] as const).map((category) => (
              <button
                key={category}
                type="button"
                aria-pressed={filter === category}
                onClick={() => setFilter(category)}
              >
                {labels[category]}
              </button>
            ))}
          </div>
          <div className="word-template-library">
            {[...builtins, ...custom.filter(template => !template.journal)]
              .filter(template => (filter === 'all' || template.category === filter) && matches(template.name))
              .map(template => card(template))}
            {newButton}
          </div>
          {(filter === 'all' || filter === 'research') &&
            [...journals.values()].filter(journal => [journal.name, ...journal.aliases, ...journal.variants.map(variant => variant.name)]
              .some(matches)).map(journal => (
              <details key={journal.name} data-testid="word-template-journal">
                <summary>
                  {journal.name} · {journal.variants.some(variant => formatModules(variant.rules).length)
                    ? labels.coveragePartial
                    : journal.variants.some(variant => variant.coverage === 'unsupported')
                      ? labels.coverageUnsupported
                      : journal.variants.length ? labels.otherFormat : labels.catalog}
                </summary>
                {journal.variants.length ? <div className="word-template-library">
                  {journal.variants.map(template => {
                    const variant = template.variant === 'Initial submission' ? labels.initialSubmission :
                      template.variant === 'Revision' ? labels.revision :
                      template.variant === 'Publication / final manuscript' ? labels.finalSubmission : template.variant
                    const label = template.origin === 'manuweave' ? variant ?? template.name : template.name
                    return card(template, label, `${journal.name} · ${label}`)
                  })}
                </div> : <p>{labels.catalogDescription} {journal.listedUrl && <code>{journal.listedUrl}</code>}</p>}
              </details>
            ))}
        </Dialog>
      )}
      {dialog === 'create' && (
        <Dialog title={labels.newTemplate} close={dismiss}>
          <div className="word-template-methods">
            <button type="button" onClick={() => edit(newTemplate(), false)}>
              <Pencil />
              <span>
                <strong>{labels.manual}</strong>
                <small>{labels.manualHint}</small>
              </span>
            </button>
            <button
              type="button"
              onClick={() => {
                setDialogError('')
                setDialog('material')
              }}
            >
              <FileText />
              <span>
                <strong>{labels.material}</strong>
                <small>{labels.materialHint}</small>
              </span>
            </button>
            <button
              type="button"
              onClick={() => {
                setDialogError('')
                setDialog('public')
              }}
            >
              <Globe />
              <span>
                <strong>{labels.public}</strong>
                <small>{labels.publicHint}</small>
              </span>
            </button>
          </div>
        </Dialog>
      )}
      {(dialog === 'material' || dialog === 'public') && (
        <Dialog title={labels[dialog]} close={dismiss}>
          <form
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
            {dialog === 'material' ? (
              <>
                <label className="word-template-upload">
                  {labels.attach}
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
                {materialTitle && <span className="word-template-file">{materialTitle}</span>}
                <label>
                  {labels.materialText}
                  <textarea
                    rows={6}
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
                <p>{labels.materialPrivacy}</p>
              </>
            ) : (
              <>
                <label>
                  {labels.searchTarget}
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
                <p>{labels.publicPrivacy}</p>
              </>
            )}
            {(dialogError || busy) && <p role="status">{dialogError || labels.generating}</p>}
            <footer>
              <button type="button" onClick={() => setDialog('create')}>
                {labels.back}
              </button>
              <button type="button" onClick={() => edit(newTemplate(), false)}>
                {labels.manual}
              </button>
              {busy && run && (
                <button type="button" onClick={() => void stop()}>
                  {labels.stop}
                </button>
              )}
              <button
                className="word-template-primary"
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
        <Dialog title={isBuiltin(draft) ? labels.details : labels.edit} close={dismiss}>
          <form onSubmit={save}>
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
                <span>{labels.sample}</span>
                <SamplePage template={draft} large />
                <small>
                  {labels.version} {draft.revision} · {labels[draft.origin]}
                </small>
              </aside>
            </div>
            <p>{labels.scope}</p>
            <p>{labels.unsupported}</p>
            {(draft.sources.length > 0 || draft.notes.length > 0 || Boolean(draft.gaps?.length)) && (
              <section className="word-template-evidence">
                <h3>
                  <BookOpen size={16} />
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
            {dialogError && <p role="alert">{dialogError}</p>}
            <footer>
              <button type="button" onClick={dismiss}>
                {labels.close}
              </button>
              {isBuiltin(draft) ? (
                <button
                  className="word-template-primary"
                  type="button"
                  onClick={() => edit(draft, true)}
                >
                  {labels.duplicate}
                </button>
              ) : (
                <button className="word-template-primary" type="submit">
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
