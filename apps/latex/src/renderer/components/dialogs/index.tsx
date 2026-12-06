import { useEffect, useId, useRef, useState } from 'react'
import type { FormEvent, ReactNode } from 'react'
import type { Lang } from '@neuprose/i18n'
import { Dropdown } from '@neuprose/ui'
import { LATEX_TEMPLATES } from '../../templates'
import type { LatexTemplate } from '../../templates'
import { labelsFor } from './dialog-strings'
import { LATEX_SYMBOLS } from './latex-symbols'
import { BIB_TYPES, bibSnippet, figurePath, figureSnippet, relativePath, tableSnippet, validLabel } from './snippets'
import type { BibField, BibType } from './snippets'
import './dialogs.css'

type DialogProps = { lang: Lang; onClose: () => void }
type InsertProps = DialogProps & { onInsert: (snippet: string) => void }

function Dialog({ title, lang, onClose, children, extraClass = '' }: DialogProps & {
  title: string; children: ReactNode; extraClass?: string
}) {
  const id = useId()
  const ref = useRef<HTMLDialogElement>(null)
  const closeRef = useRef(onClose)
  closeRef.current = onClose
  useEffect(() => {
    const dialog = ref.current
    if (!dialog) return
    const previous = document.activeElement
    if (typeof dialog.showModal === 'function') dialog.showModal()
    else dialog.setAttribute('open', '')
    const initial = dialog.querySelector<HTMLElement>('[data-dialog-initial]') ?? dialog.querySelector('button')
    initial?.focus()
    return () => {
      const active = document.activeElement
      const shouldRestore = !active || active === document.body || dialog.contains(active)
      if (dialog.open && typeof dialog.close === 'function') dialog.close()
      if (shouldRestore && previous instanceof HTMLElement && previous.isConnected) previous.focus()
    }
  }, [])
  return <dialog ref={ref} className={`latex-dialog ${extraClass}`} aria-labelledby={id}
    onCancel={event => { event.preventDefault(); closeRef.current() }}
    onKeyDown={event => {
      if (event.key !== 'Escape') return
      event.preventDefault()
      event.stopPropagation()
      closeRef.current()
    }}
    onClick={event => {
      if (event.target !== event.currentTarget) return
      const bounds = event.currentTarget.getBoundingClientRect()
      if (event.clientX < bounds.left || event.clientX > bounds.right || event.clientY < bounds.top || event.clientY > bounds.bottom) onClose()
    }}>
    <header className="latex-dialog__header">
      <h2 id={id}>{title}</h2>
      <button className="latex-dialog__close" type="button" onClick={onClose} aria-label={labelsFor(lang).close}>×</button>
    </header>
    {children}
  </dialog>
}

function Footer({ lang, onClose, label, disabled, destructive }: DialogProps & { label: string; disabled?: boolean; destructive?: boolean }) {
  return <footer className="latex-dialog__footer">
    <button type="button" onClick={onClose}>{labelsFor(lang).cancel}</button>
    <button type="submit" className={destructive ? 'latex-dialog__delete' : 'latex-dialog__primary'} disabled={disabled}>{label}</button>
  </footer>
}

function CaptionFields({ lang, caption, label, setCaption, setLabel }: {
  lang: Lang; caption: string; label: string; setCaption: (value: string) => void; setLabel: (value: string) => void
}) {
  const labels = labelsFor(lang)
  return <div className="latex-dialog__row">
    <label className="latex-dialog__field">{labels.caption}<input value={caption} placeholder={labels.optional} onChange={event => setCaption(event.target.value)} /></label>
    <label className="latex-dialog__field">{labels.label}<input value={label} placeholder={labels.optional} onChange={event => setLabel(event.target.value)} /></label>
  </div>
}

export function TemplateGalleryModal({ lang, onClose, onSelect }: DialogProps & { onSelect: (template: LatexTemplate) => void }) {
  const labels = labelsFor(lang)
  const templateLang = lang === 'zh' || lang === 'zh-TW' ? lang : 'en'
  return <Dialog lang={lang} onClose={onClose} title={labels.template} extraClass="latex-dialog--wide">
    <div className="latex-dialog__body">
      <p>{labels.templateHelp}</p>
      <div className="latex-template-grid">
        {LATEX_TEMPLATES.map((template, index) => <button key={template.id} className="latex-template-card" type="button"
          data-dialog-initial={index === 0 ? '' : undefined} onClick={() => onSelect(template)}>
          <strong>{template.title[templateLang]}</strong><span>{template.description[templateLang]}</span>
        </button>)}
      </div>
    </div>
  </Dialog>
}

export function SymbolPickerPopover({ lang, onClose, onInsert }: InsertProps) {
  const id = useId()
  const labels = labelsFor(lang)
  const [query, setQuery] = useState('')
  const ref = useRef<HTMLDivElement>(null)
  const closeRef = useRef(onClose)
  closeRef.current = onClose
  useEffect(() => {
    const previous = document.activeElement
    ref.current?.querySelector('input')?.focus()
    const outside = (event: PointerEvent) => {
      if (event.target instanceof Node && !ref.current?.contains(event.target) && !((previous instanceof HTMLElement) && previous.contains(event.target))) closeRef.current()
    }
    document.addEventListener('pointerdown', outside)
    return () => { document.removeEventListener('pointerdown', outside) }
  }, [])
  const search = query.trim().toLowerCase()
  const groups = LATEX_SYMBOLS.flatMap(group => {
    const entries: ReadonlyArray<readonly [string, string]> = group.entries
    const visible = entries.filter(([glyph, command]) => glyph.includes(search) || command.toLowerCase().includes(search))
    return visible.length ? [{ category: group.category, entries: visible }] : []
  })
  const restoreTrigger = () => {
    const previous = triggerRef.current
    onClose()
    if (previous?.isConnected) previous.focus()
  }
  const triggerRef = useRef(document.activeElement instanceof HTMLElement ? document.activeElement : null)
  return <div ref={ref} className="latex-symbol-popover" role="dialog" aria-labelledby={id}
    onKeyDown={event => { if (event.key === 'Escape') { event.stopPropagation(); restoreTrigger() } }}>
    <header className="latex-dialog__header"><h2 id={id}>{labels.symbol}</h2>
      <button type="button" className="latex-dialog__close" onClick={restoreTrigger} aria-label={labels.close}>×</button></header>
    <div className="latex-dialog__body">
      <input type="search" value={query} placeholder={labels.symbolSearch} aria-label={labels.symbolSearch} onChange={event => setQuery(event.target.value)} />
      <p>{labels.symbolHelp}</p>
      {!groups.length && <p role="status">{labels.symbolNone}</p>}
      {groups.map(({ category, entries }) => <section key={category}>
        <h3>{labels[category]}</h3><div className="latex-symbol-grid">
          {entries.map(([glyph, command]) => <button key={command} type="button" title={command} aria-label={`${glyph} ${command}`} onClick={() => onInsert(command)}>{glyph}</button>)}
        </div>
      </section>)}
    </div>
  </div>
}

export function TableWizardModal({ lang, onClose, onInsert }: InsertProps) {
  const labels = labelsFor(lang)
  const [rowCount, setRows] = useState('3')
  const [columnCount, setColumns] = useState('3')
  const [cellValues, setCells] = useState<Record<string, string>>({})
  const [caption, setCaption] = useState('')
  const [label, setLabel] = useState('')
  const [error, setError] = useState('')
  const rows = Math.min(20, Math.max(1, Math.trunc(Number(rowCount)) || 1))
  const columns = Math.min(12, Math.max(1, Math.trunc(Number(columnCount)) || 1))
  const cleanLabel = label.trim()
  const submit = (event: FormEvent) => {
    event.preventDefault()
    if (cleanLabel && !validLabel(cleanLabel)) { setError(labels.badLabel); return }
    const cells = Array.from({ length: rows }, (_, row) => Array.from({ length: columns }, (_, column) => cellValues[`${row}-${column}`] ?? ''))
    onInsert(tableSnippet(cells, caption, cleanLabel))
  }
  return <Dialog lang={lang} onClose={onClose} title={labels.table} extraClass="latex-dialog--wide">
    <form onSubmit={submit}>
      <div className="latex-dialog__body">
        <p>{labels.tableHelp}</p>
        <div className="latex-dialog__row">
          <label className="latex-dialog__field">{labels.rows}<input data-dialog-initial type="number" min={1} max={20} value={rowCount} required onChange={event => setRows(event.target.value)} /></label>
          <label className="latex-dialog__field">{labels.columns}<input type="number" min={1} max={12} value={columnCount} required onChange={event => setColumns(event.target.value)} /></label>
        </div>
        <CaptionFields lang={lang} caption={caption} label={label} setCaption={setCaption} setLabel={setLabel} />
        <div className="latex-table-grid"><table><tbody>
          {Array.from({ length: rows }, (_, row) => <tr key={row}>
            {Array.from({ length: columns }, (_, column) => {
              const key = `${row}-${column}`
              const Cell = row === 0 ? 'th' : 'td'
              return <Cell key={key} scope={row === 0 ? 'col' : undefined}>
                <input aria-label={`${labels.row} ${row + 1}; ${labels.column} ${column + 1}`} value={cellValues[key] ?? ''}
                  placeholder={row === 0 ? `${labels.column} ${column + 1}` : ''}
                  onChange={event => setCells(current => ({ ...current, [key]: event.target.value }))} />
              </Cell>
            })}
          </tr>)}
        </tbody></table></div>
        {error && <p className="latex-dialog__error" role="alert">{error}</p>}
      </div>
      <Footer lang={lang} onClose={onClose} label={labels.insert} />
    </form>
  </Dialog>
}

export function FigureWizardModal({ lang, onClose, onInsert, paths = [], onImport }: InsertProps & {
  paths?: readonly string[]; onImport?: () => Promise<string | null>
}) {
  const labels = labelsFor(lang)
  const pathList = useId()
  const [path, setPath] = useState('')
  const [width, setWidth] = useState('80')
  const [caption, setCaption] = useState('')
  const [label, setLabel] = useState('')
  const [error, setError] = useState('')
  const [importing, setImporting] = useState(false)
  const importImage = async () => {
    if (!onImport || importing) return
    setImporting(true)
    setError('')
    try { const result = await onImport(); if (result) setPath(result) }
    catch { setError(labels.importFailed) }
    finally { setImporting(false) }
  }
  const submit = (event: FormEvent) => {
    event.preventDefault()
    if (importing) return
    const cleanPath = figurePath(path)
    const cleanLabel = label.trim()
    if (!cleanPath) { setError(labels.badPath); return }
    if (cleanLabel && !validLabel(cleanLabel)) { setError(labels.badLabel); return }
    onInsert(figureSnippet(cleanPath, Math.min(100, Math.max(1, Number(width) || 80)), caption, cleanLabel))
  }
  const images = paths.filter(path => /\.(pdf|png|jpe?g|eps)$/i.test(path))
  return <Dialog lang={lang} onClose={onClose} title={labels.figure}>
    <form onSubmit={submit}>
      <div className="latex-dialog__body">
        <p>{labels.figureHelp}</p>
        <div className="latex-dialog__row latex-dialog__path-row">
          <label className="latex-dialog__field">{labels.figurePath}<input data-dialog-initial required value={path} list={images.length ? pathList : undefined}
            placeholder="figures/example.png" onChange={event => setPath(event.target.value)} /></label>
          {images.length > 0 && <datalist id={pathList}>{images.map(item => <option key={item} value={item} />)}</datalist>}
          {onImport && <button type="button" onClick={() => { void importImage() }} disabled={importing}>{importing ? labels.importing : labels.importImage}</button>}
        </div>
        <label className="latex-dialog__field">{labels.figureWidth}<input type="number" min={1} max={100} required value={width} onChange={event => setWidth(event.target.value)} /></label>
        <CaptionFields lang={lang} caption={caption} label={label} setCaption={setCaption} setLabel={setLabel} />
        {error && <p className="latex-dialog__error" role="alert">{error}</p>}
      </div>
      <Footer lang={lang} onClose={onClose} disabled={importing} label={labels.insert} />
    </form>
  </Dialog>
}

export function BibEntryModal({ lang, onClose, onInsert }: InsertProps) {
  const labels = labelsFor(lang)
  const [type, setType] = useState<BibType>('article')
  const [key, setKey] = useState('')
  const [fields, setFields] = useState<Partial<Record<BibField, string>>>({})
  const [error, setError] = useState('')
  const specific: BibField[] = type === 'article' ? ['journal'] : type === 'book' ? ['publisher'] : type === 'inproceedings' ? ['booktitle'] : []
  const visible: BibField[] = ['title', 'author', 'year', ...specific, 'doi', 'url']
  const submit = (event: FormEvent) => {
    event.preventDefault()
    const clean = key.trim()
    if (!validLabel(clean)) { setError(labels.invalidBibKey); return }
    onInsert(bibSnippet(type, clean, visible.map(field => [field, fields[field] ?? ''])))
  }
  return <Dialog lang={lang} onClose={onClose} title={labels.bib}>
    <form onSubmit={submit}>
      <div className="latex-dialog__body">
        <p>{labels.bibHelp}</p>
        <div className="latex-dialog__row">
          <div className="latex-dialog__field"><span aria-hidden="true">{labels.entryType}</span><Dropdown<BibType> value={type} onPick={setType}
            ariaLabel={labels.entryType} options={BIB_TYPES.map(value => ({ value, label: labels[value] }))} /></div>
          <label className="latex-dialog__field">{labels.citationKey}<input data-dialog-initial required value={key} onChange={event => setKey(event.target.value)} /></label>
        </div>
        <div className="latex-dialog__row">{visible.map(field => <label className="latex-dialog__field" key={field}>{labels[field]}
          <input required={field === 'title'} placeholder={field !== 'title' ? labels.optional : undefined} value={fields[field] ?? ''}
            onChange={event => setFields(current => ({ ...current, [field]: event.target.value }))} /></label>)}</div>
        {error && <p className="latex-dialog__error" role="alert">{error}</p>}
      </div>
      <Footer lang={lang} onClose={onClose} label={labels.insert} />
    </form>
  </Dialog>
}

export function FileActionModal({ lang, onClose, action, path = '', onSubmit }: DialogProps & {
  action: 'create' | 'directory' | 'rename' | 'delete'; path?: string; onSubmit: (path: string) => void | Promise<void>
}) {
  const labels = labelsFor(lang)
  const [value, setValue] = useState(path)
  const [pending, setPending] = useState(false)
  const [error, setError] = useState('')
  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (pending) return
    const clean = action === 'delete' ? path : relativePath(value)
    if (!clean) { setError(labels.badPath); return }
    setPending(true)
    setError('')
    try { await onSubmit(clean) }
    catch (cause) { setError(cause instanceof Error && cause.message ? cause.message : labels.fileFailed) }
    finally { setPending(false) }
  }
  const dismiss = () => { if (!pending) onClose() }
  return <Dialog lang={lang} onClose={dismiss} title={labels[action]}>
    <form onSubmit={event => { void submit(event) }}>
      <div className="latex-dialog__body">
        {action === 'delete' ? <p tabIndex={-1} data-dialog-initial>{labels.deleteHelp(path)}</p>
          : <label className="latex-dialog__field">{labels.path}<input data-dialog-initial required value={value}
            placeholder={action === 'directory' ? 'chapters/appendix' : 'chapters/introduction.tex'} disabled={pending} onChange={event => setValue(event.target.value)} /></label>}
        {error && <p className="latex-dialog__error" role="alert">{error}</p>}
      </div>
      <Footer lang={lang} onClose={dismiss} label={labels[action]} disabled={pending || (action === 'rename' && value.trim() === path)} destructive={action === 'delete'} />
    </form>
  </Dialog>
}
