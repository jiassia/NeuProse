import { useEffect, useRef, useState } from 'react'
import { NodeViewContent, NodeViewWrapper } from '@tiptap/react'
import type { NodeViewProps } from '@tiptap/react'
import { Dropdown } from '@neuprose/ui'
import { t } from '../i18n/locale'
import { DIAGRAM_LANGUAGES, diagramLanguage, renderDiagram } from './diagrams'
import type { DiagramLanguage, DiagramResult } from './diagrams'
import { parseTextMindMap, textMindMapToMermaid } from './text-mindmap'

const LANGUAGES = [
  'plaintext',
  'bash',
  'c',
  'cpp',
  'csharp',
  'css',
  'diff',
  'dockerfile',
  'go',
  'graphql',
  'html',
  'java',
  'javascript',
  'json',
  'kotlin',
  'lua',
  'markdown',
  'objectivec',
  'php',
  'python',
  'r',
  'ruby',
  'rust',
  'scala',
  'scss',
  'sql',
  'swift',
  'typescript',
  'xml',
  'yaml',
  ...DIAGRAM_LANGUAGES,
].sort()

const RERENDER_DEBOUNCE_MS = 300

export function CodeBlockView({ node, updateAttributes, editor, getPos }: NodeViewProps) {
  const [copied, setCopied] = useState(false)
  const copyTimerRef = useRef<number | null>(null)
  const mountedRef = useRef(true)
  const previewRef = useRef<HTMLDivElement | null>(null)
  const language = String(node.attrs.language ?? '') || 'plaintext'
  const source = node.textContent
  const position = getPos()
  const previous = position === undefined ? null : editor.state.doc.resolve(position).nodeBefore
  const textMap = language === 'plaintext' && previous?.type.name === 'heading' && /思维导图|mind\s*map/i.test(previous.textContent)
    ? parseTextMindMap(source)
    : null
  const textMapSource = textMap ? textMindMapToMermaid(textMap) : null
  const diagramLang = diagramLanguage(language) ?? (textMapSource ? 'mermaid' : null)
  const diagramSource = textMapSource ?? source

  const [rendered, setRendered] = useState<{
    language: DiagramLanguage
    result: DiagramResult
  } | null>(null)

  const diagram = rendered && rendered.language === diagramLang ? rendered.result : null
  const hasDiagramRef = useRef(false)
  hasDiagramRef.current = diagram !== null
  const [caretInside, setCaretInside] = useState(false)

  useEffect(() => {
    const preview = previewRef.current
    if (!preview?.querySelector('svg.mindmapDiagram')) return
    preview.scrollLeft = Math.max(0, (preview.scrollWidth - preview.clientWidth) / 2)
  }, [diagram])

  useEffect(() => {
    mountedRef.current = true
    return () => {
      mountedRef.current = false
      if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current)
    }
  }, [])

  useEffect(() => {
    if (!diagramLang) return
    const update = () => {
      const pos = getPos()
      if (pos === undefined) return

      const current = editor.state.doc.nodeAt(pos)
      if (!current) return
      const { from, to } = editor.state.selection
      setCaretInside(from >= pos && to <= pos + current.nodeSize)
    }
    update()
    editor.on('selectionUpdate', update)
    return () => {
      editor.off('selectionUpdate', update)
    }
  }, [editor, getPos, diagramLang])

  useEffect(() => {
    if (!diagramLang || !diagramSource.trim()) {
      setRendered(null)
      return
    }
    let cancelled = false

    const delay = hasDiagramRef.current ? RERENDER_DEBOUNCE_MS : 0
    const timer = window.setTimeout(() => {
      void renderDiagram(diagramLang, diagramSource).then((result) => {
        if (!cancelled) setRendered({ language: diagramLang, result })
      })
    }, delay)
    return () => {
      cancelled = true
      window.clearTimeout(timer)
    }
  }, [diagramLang, diagramSource])

  const copy = () => {
    void navigator.clipboard
      .writeText(node.textContent)
      .then(() => {
        if (!mountedRef.current) return
        if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current)
        setCopied(true)
        copyTimerRef.current = window.setTimeout(() => {
          copyTimerRef.current = null
          setCopied(false)
        }, 1500)
      })
      .catch(() => {})
  }

  const editSource = () => {
    const pos = getPos()
    if (pos === undefined || !editor.isEditable) return
    editor
      .chain()
      .focus()
      .setTextSelection(pos + node.nodeSize - 1)
      .run()
  }

  const hasPicture = diagram?.ok === true
  const showSource = !hasPicture || caretInside
  const error = diagram && !diagram.ok && source.trim() ? diagram.error : null

  const className = [
    'md-codeblock',
    diagramLang && 'md-diagram',
    textMapSource && 'md-text-mindmap',
    !showSource && 'md-diagram-collapsed',
  ]
    .filter(Boolean)
    .join(' ')

  return (
    <NodeViewWrapper className={className} data-diagram={hasPicture ? 'rendered' : undefined}>
      <div className="md-codeblock-bar" contentEditable={false}>
        <Dropdown
          className="md-codeblock-lang"
          value={LANGUAGES.includes(language) ? language : 'plaintext'}
          disabled={!editor.isEditable}
          options={LANGUAGES.map((lang) => ({ value: lang, label: lang }))}
          onPick={(lang) => updateAttributes({ language: lang === 'plaintext' ? null : lang })}
        />
        <button
          type="button"
          className="md-codeblock-copy"
          onClick={copy}
          aria-live="polite"
          aria-label={copied ? t('codeCopied') : t('codeCopy')}
        >
          {copied ? t('codeCopied') : t('codeCopy')}
        </button>
      </div>
      <pre>
        <NodeViewContent<'code'> as="code" />
      </pre>
      {error && (
        <div className="md-diagram-error" contentEditable={false}>
          {t('mermaidError')}: {error}
        </div>
      )}
      {diagram?.ok && (
        <div
          ref={previewRef}
          className="md-diagram-preview"
          contentEditable={false}
          onClick={editSource}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault()
              editSource()
            }
          }}
          role="button"
          tabIndex={0}
          dangerouslySetInnerHTML={{ __html: diagram.svg }}
        />
      )}
    </NodeViewWrapper>
  )
}
