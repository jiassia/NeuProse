import katex from 'katex'
import { EditorView, hoverTooltip } from '@codemirror/view'
import { latexFormulaAt, MAX_FORMULA_LENGTH } from './structure'

export function renderLatexFormula(
  source: string,
  dom: HTMLElement,
  displayMode: boolean,
): boolean {
  if (!source.trim() || source.length > MAX_FORMULA_LENGTH) return false
  try {
    katex.render(source, dom, {
      displayMode,
      trust: false,
      throwOnError: true,
      strict: 'error',
      maxExpand: 100,
      maxSize: 20,
      globalGroup: false,
    })
    return true
  } catch {
    dom.replaceChildren()
    return false
  }
}

export const latexMathHover = [
  hoverTooltip(
    (view, pos, side) => {
      const formula = latexFormulaAt(view.state.doc, side < 0 ? Math.max(0, pos - 1) : pos)
      if (!formula) return null
      const { from, to, bodyFrom, bodyTo, displayMode } = formula
      const dom = view.dom.ownerDocument.createElement('div')
      dom.className = 'cm-latex-math-hover'
      dom.setAttribute('data-doc-content', '')
      const environment = /\\begin[ \t]*\{[ \t]*(alignat|align|flalign|gather)\*?[ \t]*\}/.exec(
        view.state.sliceDoc(from, bodyFrom),
      )?.[1]
      const name =
        environment === 'gather' ? 'gathered' : environment === 'alignat' ? 'alignedat' : 'aligned'
      const source = view.state.sliceDoc(bodyFrom, bodyTo)
      const wrapped = environment ? `\\begin{${name}}${source}\\end{${name}}` : source
      if (!renderLatexFormula(wrapped, dom, displayMode)) return null
      const selection = view.state.selection.main
      const selected = !selection.empty && selection.from < to && selection.to > from
      if (!selected) return { pos: from, end: to, above: true, create: () => ({ dom }) }

      // Anchor on the hovered line, not the opening delimiter on a different
      // line. Include the floating toolbar in the area CodeMirror must clear
      // even when it flips the preview above the line near the viewport edge.
      const getCoords = () => {
        const line = view.coordsAtPos(pos, side)
        if (!line) return { left: -1, right: -1, top: -1, bottom: -1 }
        const bar = view.dom.closest('.latex-editor-host')?.querySelector<HTMLElement>('.latex-format-float')
        if (!bar || getComputedStyle(bar).visibility === 'hidden') return line
        const bounds = bar.getBoundingClientRect()
        return {
          left: line.left, right: line.right,
          top: Math.min(line.top, bounds.top - 8),
          bottom: Math.max(line.bottom, bounds.bottom + 8),
        }
      }
      return { pos: from, end: to, above: false, create: () => ({ dom, getCoords }) }
    },
    { hideOn: (tr) => tr.docChanged },
  ),
  EditorView.baseTheme({
    '.cm-latex-math-hover': {
      padding: '7px 10px',
      maxWidth: 'min(480px, 85vw)',
      maxHeight: '280px',
      overflow: 'auto',
    },
    '.cm-latex-math-hover .katex-display': { margin: '0' },
  }),
]
