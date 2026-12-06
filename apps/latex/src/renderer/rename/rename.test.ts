import { describe, expect, it } from 'vitest'
import { EditorState, Transaction } from '@codemirror/state'
import { history, isolateHistory, undo } from '@codemirror/commands'
import { createRenamePlan, createRenameSnapshot, targetAt, type RenameFile } from './rename'

function file(path: string, text: string, dirty = false): RenameFile {
  return { fileId: path, relativePath: path, revision: 'disk-1', diskRevision: 'disk-1', text, dirty, readOnly: false }
}

describe('explicit reference rename', () => {
  it('lists safe same-letter candidates and applies only chosen literal math occurrences in the current file as one undo step', () => {
    const text = [
      '\\documentclass{article}', '\\usepackage{amsmath}', '\\newcommand{\\hidden}{\\(a\\)}', '\\begin{document}',
      'A word and a standalone a in prose. \\input{chapter}',
      'Chosen $a+2=7+a-5$ and unrelated $a+3=11$.',
      '\\begin{equation}', '\\frac{a}{2}+\\text{data a}+\\label{eq:a}5 % a and $a$', '\\end{equation}',
      '% $a+9$', '\\verb|$a+10$|', '\\begin{verbatim}', '$a+11$', '\\end{verbatim}',
      'Unknown macro $a+\\custom{a}$, math word $data$, and terminal $a+12', '\\end{document}',
    ].join('\n')
    const snapshot = createRenameSnapshot([file('main.tex', text), file('chapter.tex', 'Other meaning $a+42$.')], 'main.tex')
    const first = text.indexOf('a+2'), secondInSameFormula = text.indexOf('a-5')
    const target = targetAt(snapshot, 'main.tex', first)
    expect(target).toEqual({ kind: 'math', name: 'a', fileId: 'main.tex', from: first })
    const preview = createRenamePlan(snapshot, target!, 'b')
    expect(preview.problems).toEqual([])
    expect(preview.occurrences).toEqual([])
    expect(preview.mathCandidates?.map(hit => hit.from)).toEqual([first, secondInSameFormula, text.indexOf('a+3'), text.indexOf('{a}{2}') + 1])
    const chosen = createRenamePlan(snapshot, target!, 'b', new Set([first, secondInSameFormula, text.indexOf('a+9')]))
    expect(chosen.occurrences.map(hit => hit.from)).toEqual([first, secondInSameFormula])
    expect(chosen.occurrences.map(hit => hit.after)).toEqual([
      'Chosen $b+2=7+a-5$ and unrelated $a+3=11$.', 'Chosen $a+2=7+b-5$ and unrelated $a+3=11$.',
    ])
    let state = EditorState.create({ doc: text, extensions: [history()] })
    state = state.update({ changes: chosen.occurrences.map(hit => ({ from: hit.from, to: hit.to, insert: hit.insert })),
      annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.rename')] }).state
    expect(state.doc.toString()).toBe(text.replace('a+2=7+a-5', 'b+2=7+b-5'))
    expect(undo({ state, dispatch: transaction => { state = transaction.state } })).toBe(true)
    expect(state.doc.toString()).toBe(text)
    expect(targetAt(snapshot, 'main.tex', text.indexOf('a+10'))).toBeNull()
    expect(targetAt(snapshot, 'main.tex', text.indexOf('a+12'))).toBeNull()
    expect(targetAt(snapshot, 'main.tex', text.indexOf('eq:a') + 2)).toEqual({ kind: 'label', name: 'eq:a' })
  })

  it('rejects a chosen formula collision but allows the new letter in a different formula', () => {
    const text = '$a+b$; \\[a+2\\]; prose a and \\(data+a\\).'
    const snapshot = createRenameSnapshot([file('main.tex', text)], 'main.tex')
    const target = targetAt(snapshot, 'main.tex', 1)!
    expect(createRenamePlan(snapshot, target, 'b', new Set([1])).problems).toContain('name-conflict')
    expect(createRenamePlan(snapshot, target, 'b', new Set([text.indexOf('a+2')])).problems).toEqual([])
    expect(createRenamePlan(snapshot, target, 'ab', new Set([1])).problems).toContain('math-invalid')
    expect(createRenamePlan(snapshot, target, 'a', new Set([1])).problems).toContain('same-name')
    const readOnly = createRenameSnapshot([{ ...file('main.tex', text), readOnly: true }], 'main.tex')
    expect(createRenamePlan(readOnly, target, 'z', new Set([1])).problems).toContain('read-only:main.tex')
  })

  it('previews a single-file preamble macro across its definition and formula, leaving prose, other names and verbatim untouched', () => {
    const text = '\\documentclass{article}\n\\newcommand{\\cohort}{259}\n\\begin{document}\n' +
      'cohort \\cohortSize $x=\\cohort$ % \\cohort\n\\verb|\\cohort|\n\\begin{verbatim}\n\\cohort\n\\end{verbatim}\n\\end{document}'
    const snapshot = createRenameSnapshot([file('main.tex', text)], 'main.tex')
    const target = targetAt(snapshot, 'main.tex', text.indexOf('=\\cohort') + 3)
    expect(target).toEqual({ kind: 'macro', name: 'cohort' })
    const plan = createRenamePlan(snapshot, target!, 'studySample')
    expect(plan.problems).toEqual([])
    expect(plan.occurrences.map(hit => hit.definition)).toEqual([true, false])
    expect(plan.occurrences.every(hit => text.slice(hit.from, hit.to) === 'cohort')).toBe(true)
    expect(createRenamePlan(snapshot, target!, 'section').problems).toContain('invalid-name')
    expect(createRenamePlan(snapshot, target!, 'cohortSize').problems).toContain('name-conflict')
    const local = createRenameSnapshot([file('main.tex', text.replace('\\newcommand{\\cohort}{259}', '{\\newcommand{\\cohort}{259}}'))], 'main.tex')
    expect(createRenamePlan(local, target!, 'newName').problems).toContain('macro-scope')
    const rebound = createRenameSnapshot([file('main.tex', text.replace('$x=', '{\\let\\cohort\\relax} $x='))], 'main.tex')
    expect(createRenamePlan(rebound, target!, 'newName').problems).toContain('macro-scope')
  })
  it('uses the selected root and unsaved source text, with exact key ranges and previews', () => {
    const main = '\\documentclass{article}\n\\input{part}\n\\bibliography{refs}\n\\cref{sec:old,sec:other}\n'
    const part = '\\label{sec:old}\n\\ref{sec:old} and \\eqref{sec:old}\n% \\ref{sec:old}\n\\verb|\\ref{sec:old}|\n'
    const files = [file('main.tex', main), file('part.tex', part, true),
      file('refs.bib', '@article{paper:old, title={Old}}\n'),
      file('other.tex', '\\documentclass{article}\n\\label{sec:old}\n\\ref{sec:old}\n')]
    const snapshot = createRenameSnapshot(files, 'main.tex')
    expect(snapshot.problems).toEqual([])
    const target = targetAt(snapshot, 'main.tex', main.indexOf('sec:old') + 2)
    expect(target).toEqual({ kind: 'label', name: 'sec:old' })
    const plan = createRenamePlan(snapshot, target!, 'sec:new')
    expect(plan.problems).toEqual([])
    expect(plan.occurrences).toHaveLength(4)
    expect(plan.occurrences.map(hit => hit.path)).toEqual(['main.tex', 'part.tex', 'part.tex', 'part.tex'])
    expect(plan.occurrences.every(hit => files.find(f => f.fileId === hit.fileId)!.text.slice(hit.from, hit.to) === 'sec:old')).toBe(true)
    expect(plan.occurrences[0].before).toBe('\\cref{sec:old,sec:other}')
    expect(plan.occurrences[0].after).toBe('\\cref{sec:new,sec:other}')
    expect(targetAt(snapshot, 'other.tex', files[3].text.indexOf('sec:old'))).toBeNull()
  })

  it('renames a BibTeX entry and citation lists, preserving notes and unrelated keys', () => {
    const source = '\\documentclass{article}\n\\addbibresource{refs.bib}\n\\citep[see old][p. 2]{other, old,old}\n'
    const bib = '@article{old, title={A}}\n@book{other, title={B}}\n'
    const snapshot = createRenameSnapshot([file('main.tex', source), file('refs.bib', bib)], 'main.tex')
    expect(targetAt(snapshot, 'refs.bib', bib.indexOf('old') + 1)).toEqual({ kind: 'citation', name: 'old' })
    expect(targetAt(snapshot, 'main.tex', source.lastIndexOf('old') + 1)).toEqual({ kind: 'citation', name: 'old' })
    const plan = createRenamePlan(snapshot, { kind: 'citation', name: 'old' }, 'new-key')
    expect(plan.problems).toEqual([])
    expect(plan.occurrences).toHaveLength(3)
    expect(plan.occurrences.filter(hit => hit.definition)).toHaveLength(1)
    expect(plan.occurrences.filter(hit => hit.path === 'main.tex').map(hit => hit.column))
      .toEqual([source.split('\n')[2].indexOf('old,old') + 1, source.split('\n')[2].lastIndexOf('old') + 1])
  })

  it('blocks duplicate definitions, name collisions, missing dependencies and split keys', () => {
    const text = '\\documentclass{article}\n\\label{old}\n\\label{old}\n\\label{taken}\n\\ref{old}\n\\input{absent}\n'
    const snapshot = createRenameSnapshot([file('main.tex', text)], 'main.tex')
    const plan = createRenamePlan(snapshot, { kind: 'label', name: 'old' }, 'taken')
    expect(plan.problems).toContain('duplicate-definition')
    expect(plan.problems).toContain('name-conflict')
    expect(plan.problems.some(problem => problem.startsWith('dependency:'))).toBe(true)
    const split = createRenameSnapshot([file('main.tex', '\\label{o% note\nld}\n\\ref{old}')], 'main.tex')
    expect(createRenamePlan(split, { kind: 'label', name: 'old' }, 'new').problems).toContain('unrepresentable')
  })

  it('reports unrecognized and unindexed references while ignoring comments and verbatim', () => {
    const text = '\\label{old}\n\\ref{old}\n\\myref{old}\n\\newcommand{\\x}{\\ref{old}}\n% \\mystery{old}\n\\verb|\\secret{old}|\n'
    const snapshot = createRenameSnapshot([file('main.tex', text)], 'main.tex')
    const plan = createRenamePlan(snapshot, { kind: 'label', name: 'old' }, 'new')
    expect(plan.problems).toEqual([])
    expect(plan.warnings).toEqual(expect.arrayContaining([expect.stringContaining('\\myref'), expect.stringContaining('\\ref')]))
    expect(plan.warnings.join('\n')).not.toContain('\\mystery')
    expect(plan.warnings.join('\n')).not.toContain('\\secret')
  })

  it('keeps all changes in one file in a single native undo event', () => {
    let state = EditorState.create({ doc: '\\label{old} \\ref{old}', extensions: [history()] })
    state = state.update({ changes: { from: state.doc.length, insert: ' user' },
      annotations: Transaction.userEvent.of('input.type') }).state
    const before = state.doc.toString()
    const snapshot = createRenameSnapshot([file('main.tex', before)], 'main.tex')
    const plan = createRenamePlan(snapshot, { kind: 'label', name: 'old' }, 'new')
    state = state.update({ changes: plan.occurrences.map(hit => ({ from: hit.from, to: hit.to, insert: hit.insert })),
      annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.rename')] }).state
    expect(state.doc.toString()).toBe('\\label{new} \\ref{new} user')
    expect(undo({ state, dispatch: transaction => { state = transaction.state } })).toBe(true)
    expect(state.doc.toString()).toBe(before)
  })
})
