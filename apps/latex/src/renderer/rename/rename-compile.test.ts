// @vitest-environment node
import { execFile } from 'node:child_process'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { createRenamePlan, createRenameSnapshot, targetAt } from './rename'

const engine = process.env.NEUPROSE_RENAME_XELATEX
it.skipIf(!engine)('compiles the renamed multi-file label twice, retaining comments and verbatim text', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'neuprose-label-compile-'))
  try {
    const sources = [
      ['main.tex', '\\documentclass{article}\n\\begin{document}\n\\input{part}\nResult: \\ref{sec:old}.\n\\end{document}\n'],
      ['part.tex', '\\section{Sample}\\label{sec:old}\n% keep \\ref{sec:old}\n\\verb|sec:old|\n'],
    ] as const
    const files = sources.map(([fileId, text]) => ({ fileId, relativePath: fileId, text, dirty: false,
      readOnly: false, revision: 'original', diskRevision: 'original' }))
    const plan = createRenamePlan(createRenameSnapshot(files, 'main.tex'), { kind: 'label', name: 'sec:old' }, 'sec:new')
    expect(plan.problems).toEqual([])
    expect(plan.occurrences).toHaveLength(2)
    for (const file of files) {
      let text = file.text
      for (const item of plan.occurrences.filter(item => item.fileId === file.fileId).sort((a, b) => b.from - a.from)) {
        text = text.slice(0, item.from) + item.insert + text.slice(item.to)
      }
      await writeFile(join(dir, file.fileId), text)
    }
    expect(await readFile(join(dir, 'part.tex'), 'utf8')).toContain('% keep \\ref{sec:old}\n\\verb|sec:old|')
    for (let pass = 0; pass < 2; pass++) await promisify(execFile)(engine!,
      ['-no-shell-escape', '-interaction=nonstopmode', '-halt-on-error', 'main.tex'], { cwd: dir, windowsHide: true, timeout: 45_000 })
    expect(await readFile(join(dir, 'main.log'), 'utf8')).not.toMatch(/undefined references|Reference .+ undefined/)
    expect(await readFile(join(dir, 'main.aux'), 'utf8')).toContain('\\newlabel{sec:new}{{1}')
    expect((await readFile(join(dir, 'main.pdf'))).subarray(0, 5).toString()).toBe('%PDF-')
  } finally { await rm(dir, { recursive: true, force: true }) }
}, 105_000)

it.skipIf(!engine)('real XeLaTeX changes only the chosen math symbols in the resulting PDF', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'neuprose-math-compile-'))
  try {
    const text = ['\\documentclass{article}', '\\begin{document}',
      'Chosen formula: $a+2=7+a-5$.', 'Different meaning: $a+3=11$.',
      'Ordinary a stays. \\verb|$a+10$|', '% $a+8$', '\\input{chapter}', '\\end{document}', ''].join('\n')
    const chapter = 'Another scope: $a+42=89$.\n'
    const source = join(dir, 'main.tex')
    await writeFile(source, text)
    await writeFile(join(dir, 'chapter.tex'), chapter)
    const { pdfToTextPages } = await import('../../../../../packages/file-parse/src/pdf')
    const compile = async () => {
      await promisify(execFile)(engine!, ['-no-shell-escape', '-interaction=nonstopmode', '-halt-on-error', 'main.tex'],
        { cwd: dir, windowsHide: true, timeout: 45_000 })
      return (await pdfToTextPages(await readFile(join(dir, 'main.pdf')))).join('').replace(/\s/g, '').replaceAll('−', '-')
    }
    const before = await compile()
    expect(before).toContain('a+2=7+a-5')
    const files = [{ fileId: 'main.tex', text }, { fileId: 'chapter.tex', text: chapter }].map(file =>
      ({ ...file, relativePath: file.fileId, dirty: false, readOnly: false, revision: 'original', diskRevision: 'original' }))
    const snapshot = createRenameSnapshot(files, 'main.tex')
    const first = text.indexOf('a+2'), second = text.indexOf('a-5')
    const target = targetAt(snapshot, 'main.tex', first)!
    const plan = createRenamePlan(snapshot, target, 'b', new Set([first, second]))
    expect(plan.problems).toEqual([])
    expect(plan.occurrences).toHaveLength(2)
    let changed = text
    for (const hit of [...plan.occurrences].reverse()) changed = changed.slice(0, hit.from) + hit.insert + changed.slice(hit.to)
    expect(changed).toBe(text.replace('a+2=7+a-5', 'b+2=7+b-5'))
    await writeFile(source, changed)
    expect(await compile()).toBe(before.replace('a+2=7+a-5', 'b+2=7+b-5'))
    expect(await readFile(join(dir, 'chapter.tex'), 'utf8')).toBe(chapter)
  } finally { await rm(dir, { recursive: true, force: true }) }
}, 105_000)
