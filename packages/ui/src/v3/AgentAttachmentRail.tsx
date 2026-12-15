import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { ChevronLeft, ChevronRight, File, FileCode2, FileText, FileSpreadsheet, Image as ImageIcon, Presentation, TriangleAlert, X } from 'lucide-react'
import type { AiV3PanelProps, ContextReference } from './types'
import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'

// A file card remounts when it moves from the composer to a pending message
// and again when history arrives. Share the same preview across those mounts.
type Preview = { url?: string; ready: Promise<string | undefined> }

export function useAttachmentPreviews(
  files: readonly ContextReference[], documentId?: string, conversationId?: string,
) {
  const previews = useMemo(() => new Map<string, Preview>(), [documentId, conversationId])
  useEffect(() => {
    if (!previews.size) return
    const active = new Set(files.map(file => file.referenceId))
    for (const id of previews.keys()) if (!active.has(id)) previews.delete(id)
  }, [files, previews])
  return previews
}

interface Props {
  previews: Map<string, Preview>
  lang: Lang
  files: readonly ContextReference[]
  history?: boolean
  load?: AiV3PanelProps['onLoadReferenceImage']
  open?: AiV3PanelProps['onViewReference']
  remove?: AiV3PanelProps['onRemoveReference']
}

function FileCard({ file, previews, load, open, remove, lang }: Omit<Props, 'files'> & { file: ContextReference }) {
  const { name, size, image, parseStatus } = file.attachment!
  const id = file.referenceId
  const card = useRef<HTMLDivElement>(null)
  const [src, setSrc] = useState(() => previews.get(id)?.url)
  const [visible, setVisible] = useState(() => typeof IntersectionObserver === 'undefined')
  // Full-resolution previews are shared across remounts but should not all
  // occupy renderer memory just because a long attachment rail is mounted.
  useEffect(() => {
    if (!image || !card.current || typeof IntersectionObserver === 'undefined') return
    const observer = new IntersectionObserver(([entry]) => {
      if (!entry) return
      setVisible(entry.isIntersecting)
      if (!entry.isIntersecting) {
        previews.delete(id)
        setSrc(undefined)
      }
    })
    observer.observe(card.current)
    return () => observer.disconnect()
  }, [id, image, previews])
  useEffect(() => {
    if (!visible || !image || !load) return
    let live = true
    let preview = previews.get(id)
    if (!preview) {
      const entry: Preview = {
        ready: load(id).then(url => {
          if (url?.match(/^data:image\/(?:png|jpeg|webp|gif);base64,/)) entry.url = url
          return entry.url
        }).catch(() => undefined),
      }
      previews.set(id, entry)
      preview = entry
    }
    setSrc(preview.url)
    if (!preview.url) void preview.ready.then(url => {
      if (live) setSrc(url)
      if (!url && previews.get(id) === preview) previews.delete(id)
    })
    return () => { live = false }
  }, [id, image, load, previews, visible])
  const warning = parseStatus === 'no-text' ? tV3Panel(lang, 'agentAttachEmpty')
    : parseStatus === 'unsupported' ? tV3Panel(lang, 'agentAttachUnsupported')
    : parseStatus === 'failed' ? tV3Panel(lang, 'agentAttachInvalid') : ''
  const ext = name.slice(name.lastIndexOf('.') + 1).toLowerCase()
  const Icon = /^(xlsx?|xlsm|csv|tsv|ods)$/.test(ext) ? FileSpreadsheet
    : /^(pptx?|odp)$/.test(ext) ? Presentation
    : /^(md|tex|json|markdown)$/.test(ext) ? FileCode2 : FileText
  const sizeLabel = size < 1024 ? size + ' B' : size < 1048576
    ? +(size / 1024).toFixed(1) + ' KB' : +(size / 1048576).toFixed(1) + ' MB'
  const detail = [ext.toUpperCase(), sizeLabel, warning].filter(Boolean).join(' · ')
  const title = [name, detail, image ? '' : tV3Panel(lang, 'attachmentOpenCopy')].filter(Boolean).join('\n')
  return (
    <div ref={card} className={'agent-file-card' + (image ? ' is-image' : '')} data-ext={ext}>
      <button type="button" className={'agent-file-open' + (image ? ' agent-file-image' : '')}
        title={title} aria-label={name} disabled={!open} onClick={() => open?.(id, src)}>
        {image ? (
          src ? <img src={src} alt={name} draggable={false} /> : <ImageIcon size={21} />
        ) : <>
          <span className="agent-file-cover"><File size={22} strokeWidth={1.55} /></span>
          <span className="agent-file-caption">
            <Icon size={15} strokeWidth={1.8} />
            <strong dir="auto">{name}</strong>
          </span>
          <small className="asp-sr-live">{detail}</small>
          {warning && <TriangleAlert className="agent-file-warning" size={14} aria-label={warning} />}
        </>}
      </button>
      {remove && <button type="button" className="agent-file-remove"
        aria-label={tV3Panel(lang, 'removeAttachment') + ' ' + name}
        onClick={() => remove(id)}><X size={13} /></button>}
    </div>
  )
}

export function AgentAttachmentRail({ files, history, ...actions }: Props) {
  const track = useRef<HTMLDivElement>(null)
  const count = files.length
  const previousCount = useRef(0)
  useLayoutEffect(() => {
    const el = track.current
    const added = count > previousCount.current
    previousCount.current = count
    if (!el) return
    if (count < 2) {
      el.removeAttribute('data-next')
      el.removeAttribute('data-prev')
      return
    }
    if (added && !history) el.scrollLeft = el.scrollWidth
    const update = () => {
      const remaining = el.scrollWidth - el.clientWidth - el.scrollLeft
      el.toggleAttribute('data-prev', el.scrollLeft > 1)
      el.toggleAttribute('data-next', remaining > 1)
    }
    function wheel(event: WheelEvent) {
      if (!el || event.ctrlKey || event.metaKey || event.defaultPrevented) return
      const delta = Math.abs(event.deltaX) > Math.abs(event.deltaY) ? event.deltaX : event.deltaY
      const unit = event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? el.clientWidth : 1
      const max = el.scrollWidth - el.clientWidth
      if (!max || !delta || (delta < 0 ? el.scrollLeft <= 0 : el.scrollLeft >= max - 1)) return
      event.preventDefault()
      event.stopPropagation()
      el.scrollLeft += delta * unit
    }
    update()
    const observer = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(update) : undefined
    observer?.observe(el)
    if (el.firstElementChild) observer?.observe(el.firstElementChild)
    el.addEventListener('scroll', update, { passive: true })
    el.addEventListener('wheel', wheel, { passive: false })
    return () => {
      observer?.disconnect()
      el.removeEventListener('scroll', update)
      el.removeEventListener('wheel', wheel)
    }
  }, [count, history])

  if (!count) return null
  function shift(direction: number) {
    const el = track.current
    if (!el) return
    el.scrollBy({
      left: direction * Math.max(el.clientWidth * 0.75, 100),
      behavior: window.matchMedia('(prefers-reduced-motion: reduce)').matches ? 'instant' : 'smooth',
    })
  }
  return (
    <div className={'agent-file-rail' + (history ? ' in-history' : '')} role="group"
      aria-label={tV3Panel(actions.lang, 'attachedFiles')}>
      <div className="agent-file-track" ref={track} onKeyDown={event => {
        if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return
        const card = (event.target as HTMLElement).closest('.agent-file-card')
        if (!card) return
        event.preventDefault()
        const next = event.key === 'ArrowLeft' ? card.previousElementSibling : card.nextElementSibling
        next?.querySelector<HTMLButtonElement>('.agent-file-open')?.focus()
      }}>
        {files.map(file => <FileCard key={file.referenceId} file={file} {...actions} />)}
      </div>
      {count > 1 && <>
        <button type="button" className="agent-file-step prev" onClick={() => shift(-1)}
          aria-label={tV3Panel(actions.lang, 'previousAttachment')}><ChevronLeft size={15} /></button>
        <button type="button" className="agent-file-step next" onClick={() => shift(1)}
          aria-label={tV3Panel(actions.lang, 'nextAttachment')}><ChevronRight size={15} /></button>
      </>}
    </div>
  )
}
