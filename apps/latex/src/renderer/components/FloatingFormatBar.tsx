import { useLayoutEffect, useRef, useState, type RefObject } from 'react'
import type { EditorSelection } from '@codemirror/state'
import type { Lang } from '@neuprose/i18n'
import { AlignCenter, Bold, Heading1, Heading2, Italic, LocateFixed, Sigma, Sparkles, Underline } from 'lucide-react'
import type { SourceEditorHandle } from '../SourceEditor'
import { formatActionLabel, formatLabel } from '../format-strings'
import type { LatexFormatAction } from '../language/latex-format'

const tools = [['bold', Bold], ['italic', Italic], ['underline', Underline], ['section', Heading1],
  ['subsection', Heading2], ['center', AlignCenter], ['inlineMath', Sigma]] as const

export function FloatingFormatBar({ editor, selection, lang, active, focusRequest, onFormat, onAsk, onSync }: {
  editor: RefObject<SourceEditorHandle | null>; selection: EditorSelection; lang: Lang; active: ReadonlySet<LatexFormatAction>
  focusRequest: number; onFormat: (action: LatexFormatAction) => void; onAsk: () => void; onSync?: () => void
}) {
  const ref = useRef<HTMLDivElement>(null)
  const [position, setPosition] = useState<{ left: number; top: number } | null>(null)
  const [dismissed, setDismissed] = useState<EditorSelection | null>(null)
  // 选区变化后清除旧的关闭记录，避免撤销回到原位置时误隐藏浮条。
  if (dismissed && !dismissed.eq(selection)) setDismissed(null)
  const [dragging, setDragging] = useState(false)
  const handledFocus = useRef(focusRequest)
  const show = !selection.main.empty && (!dismissed?.eq(selection) || focusRequest !== handledFocus.current)
  useLayoutEffect(() => {
    const view = editor.current?.getView()
    const node = ref.current
    if (!view || !node || !show) return
    let frame = 0
    const place = () => {
      const anchor = editor.current?.getSelectionCoords()
      if (!anchor || !view.dom.isConnected) { setPosition(null); return }
      const rect = node.getBoundingClientRect()
      const margin = 8
      setPosition({ left: Math.max(margin, Math.min(anchor.left - rect.width / 2, window.innerWidth - rect.width - margin)),
        top: Math.max(margin, Math.min(anchor.top - rect.height - margin >= margin ? anchor.top - rect.height - margin : anchor.bottom + margin,
          window.innerHeight - rect.height - margin)) })
    }
    const schedule = () => { cancelAnimationFrame(frame); frame = requestAnimationFrame(place) }
    const pointer = (event: PointerEvent) => {
      if (node.contains(event.target as Node)) return
      if (view.dom.contains(event.target as Node)) setDragging(true)
      else setDismissed(selection)
    }
    const release = () => { setDragging(false); schedule() }
    const key = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || (!node.contains(event.target as Node) && !view.dom.contains(event.target as Node))) return
      setDismissed(selection)
      if (node.contains(event.target as Node)) { event.preventDefault(); editor.current?.focus() }
    }
    const resize = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(schedule) : null
    resize?.observe(view.dom)
    place()
    view.scrollDOM.addEventListener('scroll', schedule, { passive: true })
    window.addEventListener('resize', schedule)
    window.addEventListener('pointerdown', pointer)
    window.addEventListener('pointerup', release)
    window.addEventListener('pointercancel', release)
    window.addEventListener('keydown', key)
    return () => {
      cancelAnimationFrame(frame); resize?.disconnect()
      view.scrollDOM.removeEventListener('scroll', schedule)
      window.removeEventListener('resize', schedule)
      window.removeEventListener('pointerdown', pointer)
      window.removeEventListener('pointerup', release)
      window.removeEventListener('pointercancel', release)
      window.removeEventListener('keydown', key)
    }
  }, [editor, selection, show])
  useLayoutEffect(() => {
    if (!focusRequest || focusRequest === handledFocus.current) return
    setDismissed(null)
    if (!position) return
    handledFocus.current = focusRequest
    ref.current?.querySelector('button')?.focus()
  }, [focusRequest, position])
  if (!show && (!focusRequest || focusRequest === handledFocus.current)) return null
  return <div ref={ref} className="latex-format-float" role="toolbar" aria-label={formatLabel(lang, 'selection')}
    data-testid="latex-format-float" style={{ left: position?.left ?? 0, top: position?.top ?? 0, visibility: position && !dragging ? 'visible' : 'hidden' }}
    onMouseDown={(event) => event.preventDefault()} onKeyDown={(event) => {
      if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return
      const buttons = [...event.currentTarget.querySelectorAll('button')]
      const at = buttons.indexOf(document.activeElement as HTMLButtonElement)
      event.preventDefault()
      const next = event.key === 'Home' ? 0 : event.key === 'End' ? buttons.length - 1 :
        (at + (event.key === 'ArrowRight' ? 1 : -1) + buttons.length) % buttons.length
      buttons[next]?.focus()
    }}>
    {tools.map(([action, Icon]) => <button key={action} type="button" aria-label={formatActionLabel(lang, action)}
      title={formatActionLabel(lang, action)} aria-pressed={active.has(action)} onClick={() => onFormat(action)}><Icon size={16} /></button>)}
    <span className="latex-format-separator" aria-hidden="true" />
    <button type="button" aria-label={formatLabel(lang, 'locatePdf')} title={formatLabel(lang, 'locatePdf')} disabled={!onSync} onClick={onSync}><LocateFixed size={16} /></button>
    <button type="button" aria-label={formatLabel(lang, 'ask')} title={formatLabel(lang, 'ask')}
      onClick={() => { setDismissed(selection); onAsk() }}><Sparkles size={16} /></button>
  </div>
}
