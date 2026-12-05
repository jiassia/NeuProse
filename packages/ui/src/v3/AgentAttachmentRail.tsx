import { useEffect, useRef, useState } from 'react'
import { ChevronLeft, ChevronRight, FileText, Image as ImageIcon, X } from 'lucide-react'
import type { AiV3PanelProps, ContextReference } from './types'
import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'

interface Props {
  lang: Lang
  files: readonly ContextReference[]
  history?: boolean
  load?: AiV3PanelProps['onLoadReferenceImage']
  open?: AiV3PanelProps['onViewReference']
  remove?: AiV3PanelProps['onRemoveReference']
}

function FileCard({ file, load, open, remove, lang }: Omit<Props, 'files'> & { file: ContextReference }) {
  const { name, size, image } = file.attachment!
  const [src, setSrc] = useState<string>()
  useEffect(() => {
    let live = true
    setSrc(undefined)
    if (image && load) void load(file.referenceId).then(url => {
      if (live && url?.match(/^data:image\/(?:png|jpeg|webp|gif);base64,/)) setSrc(url)
    }).catch(() => {})
    return () => { live = false }
  }, [file.referenceId, image, load])
  const ext = name.match(/\.([^.]+)$/)?.[1]?.toUpperCase()
  const unit = size >= 1048576 ? 'MB' : size >= 1024 ? 'KB' : 'B'
  const amount = +(size / (unit === 'MB' ? 1048576 : unit === 'KB' ? 1024 : 1)).toFixed(1)
  return <div className={'agent-file-card' + (image ? ' is-image' : '')} title={name}>
    {image ? <button type="button" className="agent-file-image" aria-label={name} onClick={() => open?.(file.referenceId)}>
      {src ? <img src={src} alt={name} /> : <ImageIcon size={23} />}
    </button> : <>
      <span className="agent-file-glyph"><FileText size={23} aria-hidden="true" /></span>
      <span className="agent-file-info"><strong>{name}</strong><small>{[ext, amount + ' ' + unit].filter(Boolean).join(' · ')}</small></span>
    </>}
    {remove && <button type="button" className="agent-file-remove" aria-label={tV3Panel(lang, 'removeAttachment') + ' ' + name} onClick={() => remove(file.referenceId)}><X size={13} /></button>}
  </div>
}

export function AgentAttachmentRail({ files, history, ...actions }: Props) {
  const track = useRef<HTMLDivElement>(null)
  const [edges, setEdges] = useState({ left: false, right: false })
  const lastId = files.at(-1)?.referenceId
  useEffect(() => {
    const el = track.current
    if (!el || history) return
    const update = () => setEdges({ left: el.scrollLeft > 1, right: el.scrollWidth - el.clientWidth - el.scrollLeft > 1 })
    el.scrollLeft = el.scrollWidth
    const observer = new ResizeObserver(update)
    observer.observe(el)
    el.addEventListener('scroll', update)
    update()
    return () => { observer.disconnect(); el.removeEventListener('scroll', update) }
  }, [lastId, history])
  if (!files.length) return null
  const move = (direction: number) => track.current?.scrollBy({ left: direction * track.current.clientWidth, behavior: 'smooth' })
  return <div className={'agent-file-rail' + (history ? ' in-history' : '')} aria-label={tV3Panel(actions.lang, 'attachedFiles')}>
    <div className="agent-file-track" ref={track}>{files.map(file => <FileCard key={file.referenceId} file={file} {...actions} />)}</div>
    {!history && edges.left && <button className="agent-file-scroll left" type="button" aria-label={tV3Panel(actions.lang, 'previousAttachment')} onClick={() => move(-1)}><ChevronLeft size={16} /></button>}
    {!history && edges.right && <button className="agent-file-scroll right" type="button" aria-label={tV3Panel(actions.lang, 'nextAttachment')} onClick={() => move(1)}><ChevronRight size={16} /></button>}
  </div>
}
