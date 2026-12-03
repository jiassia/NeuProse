import React, { useMemo, useState } from 'react'
import { ommlToLatex } from '@neuprose/docx-engine/math'
import type { ShapeRenderNode } from '@neuprose/pptx-render'
import type { ApplyTxnResult } from '../shared/ipc'
import { EquationDialog } from './components/InsertDialogs'

interface EquationSourceEditorProps {
  node: ShapeRenderNode
  slideIndex: number
  groupId?: string
  onApplied: (result: ApplyTxnResult) => void
  onClose: () => void
}

export function EquationSourceEditor({
  node,
  slideIndex,
  groupId,
  onApplied,
  onClose,
}: EquationSourceEditorProps) {
  const equations = useMemo(
    () =>
      node.mathParagraphs?.flatMap((paragraph) =>
        paragraph.runs.flatMap((run) => {
          if (!run.equation) return []
          return [{ source: run.equation.latex ?? ommlToLatex(run.equation.omml) ?? '' }]
        }),
      ) ?? [],
    [node],
  )
  const [index, setIndex] = useState(0)
  const selected = Math.min(index, Math.max(0, equations.length - 1))
  return (
    <EquationDialog
      key={`${node.sourceId}:${selected}`}
      editing
      initialValue={equations[selected]?.source ?? ''}
      equationCount={equations.length}
      equationIndex={selected}
      onEquationIndexChange={setIndex}
      onClose={onClose}
      onInsert={async (latex) => {
        const result = await window.slidesApi.applyTxn({
          ops: [
            {
              op: 'setEquation',
              target: { slide: slideIndex, el: node.sourceId },
              ...(groupId ? { group: groupId } : {}),
              equationIndex: selected,
              latex,
            },
          ],
        })
        if (!result?.applied)
          throw new Error(result?.failures?.[0]?.error ?? 'The native equation could not be saved.')
        onApplied(result)
        onClose()
      }}
    />
  )
}
