import { RangeSet, StateEffect, StateField, type EditorState, type Text } from '@codemirror/state'
import {
  Decoration,
  EditorView,
  GutterMarker,
  gutter,
  hoverTooltip,
  type DecorationSet,
} from '@codemirror/view'

export interface LatexEditorDiagnostic {
  severity: 'error' | 'warning' | 'info'
  message: string
  from?: number
  to?: number
  /** 行列编号从 1 开始；优先使用明确给出的 UTF-16 偏移。 */
  line?: number
  column?: number
}

type Severity = LatexEditorDiagnostic['severity']
interface LocatedDiagnostic {
  from: number
  to: number
  lineFrom: number
  severity: Severity
  message: string
}
const priority: Record<Severity, number> = { info: 0, warning: 1, error: 2 }
const symbol: Record<Severity, string> = { info: 'ℹ', warning: '▲', error: '●' }
const submit = StateEffect.define<{ doc: Text; diagnostics: readonly LatexEditorDiagnostic[] }>()

export function locateLatexDiagnostics(
  doc: Text,
  diagnostics: readonly LatexEditorDiagnostic[],
): LocatedDiagnostic[] {
  const result: LocatedDiagnostic[] = []
  for (const diagnostic of diagnostics.slice(0, 1000)) {
    if (!Object.hasOwn(priority, diagnostic.severity) || !diagnostic.message) continue
    const clamp = (n: number, min: number, max: number) =>
      Math.max(min, Math.min(max, Math.trunc(n)))
    const explicitFrom = diagnostic.from
    if (!Number.isFinite(explicitFrom) && !Number.isFinite(diagnostic.line)) continue
    const line = Number.isFinite(explicitFrom)
      ? doc.lineAt(clamp(explicitFrom!, 0, doc.length))
      : doc.line(clamp(diagnostic.line!, 1, doc.lines))
    const column = Number.isFinite(diagnostic.column) ? Math.trunc(diagnostic.column!) : undefined
    const begin = Number.isFinite(explicitFrom)
      ? Math.trunc(explicitFrom!)
      : column === undefined
        ? line.from + (line.text.search(/\S/) < 0 ? 0 : line.text.search(/\S/))
        : line.from + column - 1
    let from = clamp(begin, line.from, line.to)
    const hasPoint = explicitFrom !== undefined || column !== undefined
    if (hasPoint && from === line.to && from > line.from)
      from -= Array.from(line.text).at(-1)?.length ?? 1
    const width = (doc.sliceString(from, from + 2).codePointAt(0) ?? 0) > 0xffff ? 2 : 1
    const to = Number.isFinite(diagnostic.to)
      ? clamp(diagnostic.to!, from, doc.length)
      : hasPoint
        ? Math.min(line.to, from + width)
        : line.to
    result.push({
      from,
      to,
      lineFrom: line.from,
      severity: diagnostic.severity,
      message: diagnostic.message.slice(0, 4000),
    })
  }
  return result.sort(
    (a, b) => a.from - b.from || a.to - b.to || priority[b.severity] - priority[a.severity],
  )
}

class DiagnosticMarker extends GutterMarker {
  constructor(
    readonly severity: Severity,
    readonly title: string,
  ) {
    super()
  }
  eq(other: GutterMarker) {
    return (
      other instanceof DiagnosticMarker &&
      this.severity === other.severity &&
      this.title === other.title
    )
  }
  toDOM(view: EditorView): HTMLElement {
    const node = view.dom.ownerDocument.createElement('span')
    node.className = `cm-latex-diagnostic-marker cm-latex-diagnostic-${this.severity}`
    node.textContent = symbol[this.severity]
    node.title = this.title
    node.setAttribute('aria-label', this.title)
    node.setAttribute('data-doc-content', '')
    return node
  }
}

interface DiagnosticState {
  items: LocatedDiagnostic[]
  decorations: DecorationSet
  markers: RangeSet<GutterMarker>
}
const empty: DiagnosticState = { items: [], decorations: Decoration.none, markers: RangeSet.empty }
const diagnosticState = StateField.define<DiagnosticState>({
  create: () => empty,
  update(previous, tr) {
    let next = tr.docChanged ? empty : previous
    for (const effect of tr.effects) {
      if (!effect.is(submit) || effect.value.doc !== tr.newDoc) continue
      const items = locateLatexDiagnostics(tr.newDoc, effect.value.diagnostics)
      const byLine = new Map<number, LocatedDiagnostic[]>()
      for (const item of items) {
        const line = byLine.get(item.lineFrom)
        if (line) line.push(item)
        else byLine.set(item.lineFrom, [item])
      }
      next = {
        items,
        decorations: Decoration.set(
          items
            .filter(({ from, to }) => to > from)
            .map(({ from, to, severity }) =>
              Decoration.mark({
                class: `cm-latex-diagnostic-mark cm-latex-diagnostic-${severity}`,
              }).range(from, to),
            ),
          true,
        ),
        markers: RangeSet.of(
          [...byLine].map(([at, items]) => {
            const sorted = items.sort((a, b) => priority[b.severity] - priority[a.severity])
            return new DiagnosticMarker(
              sorted[0].severity,
              sorted
                .slice(0, 5)
                .map(({ message }) => message)
                .join('\n'),
            ).range(at)
          }),
          true,
        ),
      }
    }
    return next
  },
  provide: (field) => EditorView.decorations.from(field, (value) => value.decorations),
})

/** 版本不一致时丢弃结果；编辑时也会清除旧诊断。 */
export function setLatexDiagnostics(
  view: EditorView,
  version: EditorState | Text,
  diagnostics: readonly LatexEditorDiagnostic[],
): boolean {
  const doc = 'doc' in version ? version.doc : version
  if (view.state.doc !== doc || !view.state.field(diagnosticState, false)) return false
  view.dispatch({ effects: submit.of({ doc, diagnostics }) })
  return true
}

export const latexDiagnosticExtensions = [
  diagnosticState,
  gutter({
    class: 'cm-latex-diagnostic-gutter',
    markers: (view) => view.state.field(diagnosticState).markers,
  }),
  hoverTooltip(
    (view, pos, side) => {
      const at = side < 0 ? Math.max(0, pos - 1) : pos
      const items = view.state
        .field(diagnosticState)
        .items.filter(({ from, to }) => from <= at && at < to)
        .slice(0, 5)
      if (!items.length) return null
      return {
        pos: Math.max(...items.map(({ from }) => from)),
        end: Math.min(...items.map(({ to }) => to)),
        above: true,
        create: () => {
          const owner = view.dom.ownerDocument
          const dom = owner.createElement('div')
          dom.className = 'cm-latex-diagnostic-tooltip'
          dom.setAttribute('data-doc-content', '')
          for (const { severity, message } of items) {
            const row = owner.createElement('div')
            row.className = `cm-latex-diagnostic-${severity}`
            row.textContent = `${symbol[severity]} ${message}`
            dom.append(row)
          }
          return { dom }
        },
      }
    },
    { hideOn: (tr) => tr.docChanged || tr.effects.some((effect) => effect.is(submit)) },
  ),
  EditorView.baseTheme({
    '.cm-latex-diagnostic-gutter .cm-gutterElement': { padding: '0 3px' },
    '.cm-latex-diagnostic-marker': { fontSize: '10px' },
    '.cm-latex-diagnostic-error': { '--latex-diagnostic-color': 'var(--danger, #c02b2b)' },
    '.cm-latex-diagnostic-warning': { '--latex-diagnostic-color': 'var(--warning, #a46a12)' },
    '.cm-latex-diagnostic-info': { '--latex-diagnostic-color': 'var(--accent, #3674ca)' },
    '.cm-latex-diagnostic-marker, .cm-latex-diagnostic-tooltip > div': {
      color: 'var(--latex-diagnostic-color)',
    },
    '.cm-latex-diagnostic-mark': {
      textDecoration: 'underline wavy var(--latex-diagnostic-color)',
      textUnderlineOffset: '3px',
    },
    '.cm-latex-diagnostic-tooltip': {
      padding: '6px 9px',
      maxWidth: '440px',
      whiteSpace: 'pre-wrap',
      overflowWrap: 'anywhere',
    },
  }),
]
