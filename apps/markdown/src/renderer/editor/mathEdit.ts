import katex from 'katex'
import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { VIEWPORT_SAFE_MARGIN } from '@neuprose/ui'
import { t } from '../i18n/locale'

interface AnchorRect {
  left: number
  top: number
  bottom: number
}

interface OpenMathOptions {

  pos: number | null
  anchor: AnchorRect
}

let activePop: { el: HTMLElement; dispose: () => void } | null = null

function closeActive(): void {
  activePop?.dispose()
  activePop = null
}

export function openMathEditor(editor: Editor, options: OpenMathOptions): void {
  closeActive()
  const { pos, anchor } = options
  const node = pos === null ? null : editor.state.doc.nodeAt(pos)
  const isBlock = node ? node.type.name === 'blockMath' : true
  const expectedType = node?.type.name ?? null

  const targetNode = () => {
    if (pos === null) return null
    const target = editor.state.doc.nodeAt(pos)
    return target && target.type.name === expectedType ? target : null
  }

  const pop = document.createElement('div')
  pop.className = 'md-math-pop'
  pop.setAttribute('role', 'dialog')
  pop.setAttribute('aria-label', t('insertMath'))

  const input = document.createElement('textarea')
  input.className = 'as-v2-input md-math-input'
  input.rows = isBlock ? 4 : 2
  input.placeholder = t('mathPlaceholder')
  input.value = String(node?.attrs.latex ?? '')
  input.spellcheck = false

  const preview = document.createElement('div')
  preview.className = 'md-math-preview'
  preview.setAttribute('data-doc-content', '')

  const row = document.createElement('div')
  row.className = 'md-math-actions'

  if (pos !== null) {
    const select = document.createElement('button')
    select.type = 'button'
    select.className = 'as-v2-btn as-v2-btn--sm md-math-select'
    select.textContent = t('mathSelect')
    select.title = t('mathSelectTip')
    select.addEventListener('click', () => {
      if (!targetNode()) return
      close()
      editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
      editor.view.focus()
    })
    row.appendChild(select)

    const del = document.createElement('button')
    del.type = 'button'
    del.className = 'as-v2-btn as-v2-btn--sm is-danger-subtle md-math-delete'
    del.textContent = t('blockDelete')
    del.addEventListener('click', () => {
      const target = targetNode()
      if (target) {
        editor
          .chain()
          .focus()
          .deleteRange({ from: pos, to: pos + target.nodeSize })
          .run()
      }
      close()
    })
    row.appendChild(del)
  }

  const apply = document.createElement('button')
  apply.type = 'button'
  apply.className = 'as-v2-btn as-v2-btn--sm is-primary md-math-apply'
  apply.textContent = t('linkApply')
  row.appendChild(apply)

  const renderPreview = (): void => {
    const latex = input.value.trim()
    preview.classList.toggle('md-math-preview-empty', latex === '')
    if (latex === '') {
      preview.textContent = ''
      return
    }
    katex.render(latex, preview, { throwOnError: false, displayMode: isBlock })
  }
  input.addEventListener('input', renderPreview)

  const applyLatex = (): void => {
    const latex = input.value.trim()
    if (pos === null) {
      if (latex) editor.chain().focus().insertBlockMath({ latex }).run()
    } else {
      const target = targetNode()
      if (target) {
        if (!latex) {
          editor
            .chain()
            .focus()
            .deleteRange({ from: pos, to: pos + target.nodeSize })
            .run()
        } else if (target.type.name === 'blockMath') {
          editor.chain().focus().updateBlockMath({ latex, pos }).run()
        } else {
          editor.chain().focus().updateInlineMath({ latex, pos }).run()
        }
      }
    }
    close()
  }
  apply.addEventListener('click', applyLatex)

  pop.addEventListener('keydown', (event) => {
    if (event.key === 'Escape') {
      event.stopPropagation()
      close()
      editor.commands.focus()
    } else if (event.key === 'Enter' && (event.metaKey || event.ctrlKey)) {
      event.preventDefault()
      applyLatex()
    }
  })

  const onPointerDown = (event: PointerEvent): void => {
    if (!pop.contains(event.target as Node)) close()
  }
  document.addEventListener('pointerdown', onPointerDown, true)

  const onTransaction = ({ transaction }: { transaction: { docChanged: boolean } }): void => {
    if (transaction.docChanged) close()
  }
  editor.on('transaction', onTransaction)

  const close = (): void => {
    document.removeEventListener('pointerdown', onPointerDown, true)
    editor.off('transaction', onTransaction)
    pop.remove()
    if (activePop?.el === pop) activePop = null
  }

  pop.append(input, preview, row)
  document.body.appendChild(pop)
  activePop = { el: pop, dispose: close }

  renderPreview()
  const width = pop.offsetWidth
  const height = pop.offsetHeight
  const margin = VIEWPORT_SAFE_MARGIN
  const left = Math.max(margin, Math.min(anchor.left, window.innerWidth - width - margin))
  let top = anchor.bottom + 6
  if (top + height > window.innerHeight - margin) {
    top = Math.max(margin, anchor.top - height - 6)
  }
  pop.style.left = `${left}px`
  pop.style.top = `${top}px`

  input.focus()
  input.setSelectionRange(input.value.length, input.value.length)
}

export function openMathCreate(editor: Editor): void {
  const coords = editor.view.coordsAtPos(editor.state.selection.from)
  openMathEditor(editor, { pos: null, anchor: coords })
}
