import { useEffect, useRef } from 'react'
import { V2Icon } from '@neuprose/ui'
import { attachSourceInlineCompletion } from '@neuprose/ui/inline-completion'
import { useI18n } from '../i18n/locale'
import { MdStreamHud } from '../ai/MdStreamHud'
import { describeMarkdownCompletion, markdownCompletionContext, normalizeMarkdownCompletion } from '../markdown/inlineCompletion'

interface Props {

  value: string
  onChange: (value: string) => void

  onFocusChange: () => void
  onSelectionChange?: (from: number, to: number) => void
  reveal?: { from: number; to: number; source: string; scrollTop?: number; scrollLeft?: number } | null
  documentKey: () => string
}

export function SourcePane({ value, onChange, onFocusChange, onSelectionChange, documentKey, reveal }: Props) {
  const { t } = useI18n()
  const ref = useRef<HTMLTextAreaElement>(null)
  useEffect(() => {
    const area = ref.current
    if (!area || !reveal || area.value !== reveal.source) return
    area.focus()
    area.setSelectionRange(reveal.from, reveal.to)
    const line = reveal.source.slice(0, reveal.from).split('\n').length
    const lineHeight = parseFloat(getComputedStyle(area).lineHeight)
    if (reveal.scrollTop !== undefined) area.scrollTop = reveal.scrollTop
    else if (Number.isFinite(lineHeight)) area.scrollTop = Math.max(0, (line - 1) * lineHeight - area.clientHeight / 3)
    if (reveal.scrollLeft !== undefined) area.scrollLeft = reveal.scrollLeft
  }, [reveal])
  const keyRef = useRef(documentKey)
  keyRef.current = documentKey

  useEffect(() => {
    ref.current?.focus()
  }, [])

  useEffect(() => {
    const element = ref.current
    if (!element || !window.inlineCompletion) return
    let cache: { text: string; pos: number; context: ReturnType<typeof markdownCompletionContext> } | undefined
    const context = (text: string, pos: number) => {
      if (!cache || cache.text !== text || cache.pos !== pos) cache = { text, pos, context: markdownCompletionContext(text, pos) }
      return cache.context
    }
    const handle = attachSourceInlineCompletion({
      element,
      api: window.inlineCompletion,
      mode: 'markdown',
      allowMultiline: true,
      getDocumentKey: () => keyRef.current(),
      canSuggest: (text, pos) => context(text, pos) !== null,
      getContext: (text, pos) => {
        const current = context(text, pos)
        return current ? describeMarkdownCompletion(current) : ''
      },
      normalizeSuggestion: (text, snapshot) => {
        const current = context(snapshot.text, snapshot.pos)
        return current ? normalizeMarkdownCompletion(text, current) : ''
      },
    })
    return () => handle.destroy()
  }, [])

  return (
    <div className="source-pane">
      <div className="source-card">
        <MdStreamHud />
        <div className="source-head">
          <span className="source-title">
            <V2Icon name="file-code" size={16} />
            <span>{t('sourceView')}</span>
          </span>
          <span className="source-hint">{t('sourceViewHint')}</span>
        </div>
        <textarea
          ref={ref}
          className="source-textarea as-v2-scroll"
          value={value}
          spellCheck={false}
          wrap="off"
          onFocus={onFocusChange}
          onBlur={onFocusChange}
          onSelect={(e) =>
            onSelectionChange?.(e.currentTarget.selectionStart, e.currentTarget.selectionEnd)
          }
          onChange={(e) => {
            onChange(e.target.value)
            onSelectionChange?.(e.currentTarget.selectionStart, e.currentTarget.selectionEnd)
          }}
        />
      </div>
    </div>
  )
}
