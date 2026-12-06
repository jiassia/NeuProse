import { useEffect, useMemo, useRef, useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { macroStrings } from './macro-strings'
import { mathRenameStrings } from './math-strings'
import { createRenamePlan, targetAt, type RenameOccurrence, type RenamePlan, type RenameSnapshot, type RenameTarget } from './rename'
import './rename.css'

type Props = {
  lang: Lang
  fileId: string
  offset: number
  load: () => Promise<RenameSnapshot>
  apply: (snapshot: RenameSnapshot, fileId: string, occurrences: RenameOccurrence[]) => Promise<void>
  close: () => void
}

function strings(lang: Lang) {
  const zh = lang === 'zh' || lang === 'zh-TW'
  const [macro, noTarget, macroScope] = macroStrings[lang]
  const [math, mathCandidates, mathScope, mathInvalid] = mathRenameStrings[lang]
  return zh ? {
    title: '重命名引用', loading: '正在检查项目文件和未保存的编辑…', error: '无法检查项目', close: '关闭',
    label: '标签', citation: '文献键', macro, math, mathCandidates, mathScope, mathInvalid, oldName: '原名称', newName: '新名称', noTarget,
    root: '请先选择项目主文档。', partial: '项目索引不完整，请缩小项目范围后重试。',
    file: '文件无法检查', dependency: '关联文件无法确定', invalid: '请输入有效的名称，名称不能包含空白、逗号或 TeX 特殊字符。',
    same: '请输入与原名称不同的新名称。', unrepresentable: '部分键包含跨注释的文本，无法安全替换。',
    macroScope,
    duplicate: '原名称存在多个定义，请先解决重复定义。', missing: '当前主文档关联范围中未找到唯一的定义。', conflict: '新名称已经存在，可能合并不同引用。',
    readonly: '文件为只读', warning: '以下位置可能包含自定义或无法解析的引用，请人工检查：', acknowledge: '已检查这些位置，继续应用已列出的修改。',
    scope: '范围包含当前主文档及其可解析的源文件和参考文献文件。自定义引用命令需要人工检查。',
    perFile: '请逐文件检查并应用。每个文件可通过一次撤销恢复；各文件之间不提供整体撤销。修改会保留为未保存内容。',
    count: (files: number, hits: number) => `${files} 个文件，${hits} 处修改`, apply: '应用此文件', applied: '已应用', definition: '定义', reference: '引用',
    before: '修改前', after: '修改后', pending: '正在复核文件版本…', failed: '文件已变化或无法应用，请关闭后重新发起重命名。',
    unsaved: '含未保存编辑',
  } : {
    title: 'Rename references', loading: 'Checking project files and unsaved edits…', error: 'Unable to check the project', close: 'Close',
    label: 'Label', citation: 'Citation key', macro, math, mathCandidates, mathScope, mathInvalid, oldName: 'Current name', newName: 'New name', noTarget,
    root: 'Choose a project root document first.', partial: 'The project index is incomplete. Reduce the project scope and try again.',
    file: 'Cannot inspect file', dependency: 'Cannot resolve dependency', invalid: 'Enter a valid name without whitespace, commas or TeX special characters.',
    same: 'Enter a different name.', unrepresentable: 'A key crosses a comment and cannot be replaced safely.',
    macroScope,
    duplicate: 'The current name has multiple definitions. Resolve them first.', missing: 'No unique definition was found in the selected root scope.', conflict: 'The new name already exists and could merge unrelated references.',
    readonly: 'Read-only file', warning: 'These locations may contain custom or unresolved references. Review them manually:', acknowledge: 'I have reviewed these locations and want to apply the listed changes.',
    scope: 'The scope contains the selected root and its resolvable source and bibliography dependencies. Review custom reference commands manually.',
    perFile: 'Review and apply each file separately. One undo restores each file; there is no grouped undo across files. Changes remain unsaved.',
    count: (files: number, hits: number) => `${hits} changes in ${files} files`, apply: 'Apply to this file', applied: 'Applied', definition: 'Definition', reference: 'Reference',
    before: 'Before', after: 'After', pending: 'Checking file versions…', failed: 'A file changed or could not be edited. Close and start the rename again.',
    unsaved: 'Unsaved edits',
  }
}

function problemText(problem: string, s: ReturnType<typeof strings>): string {
  const labels: Record<string, string> = {
    root: s.root, partial: s.partial, 'invalid-name': s.invalid, 'same-name': s.same,
    'math-invalid': s.mathInvalid,
    unrepresentable: s.unrepresentable, 'duplicate-definition': s.duplicate,
    'missing-definition': s.missing, 'name-conflict': s.conflict, 'macro-scope': s.macroScope,
  }
  if (labels[problem]) return labels[problem]
  for (const [prefix, label] of [['file:', s.file], ['dependency:', s.dependency], ['read-only:', s.readonly]]) {
    if (problem.startsWith(prefix)) return `${label}: ${problem.slice(prefix.length)}`
  }
  return problem
}

export function RenameDialog({ lang, fileId, offset, load, apply, close }: Props) {
  const s = strings(lang)
  const ref = useRef<HTMLDialogElement>(null)
  const loadRef = useRef(load)
  const closeRef = useRef(close); closeRef.current = close
  const [snapshot, setSnapshot] = useState<RenameSnapshot | null>(null)
  const [target, setTarget] = useState<RenameTarget | null>(null)
  const [newName, setNewName] = useState('')
  const [selectedMath, setSelectedMath] = useState<Set<number>>(() => new Set())
  const [locked, setLocked] = useState<RenamePlan | null>(null)
  const [acknowledged, setAcknowledged] = useState(false)
  const [applied, setApplied] = useState<Set<string>>(() => new Set())
  const [loading, setLoading] = useState(true)
  const [pending, setPending] = useState(false)
  const [error, setError] = useState('')
  useEffect(() => {
    const dialog = ref.current!
    const previous = document.activeElement
    if (typeof dialog.showModal === 'function') dialog.showModal()
    else dialog.setAttribute('open', '')
    let alive = true
    void loadRef.current().then(value => {
      if (!alive) return
      setSnapshot(value)
      setTarget(targetAt(value, fileId, offset))
    }).catch(cause => { if (alive) setError(cause instanceof Error ? cause.message : String(cause)) })
      .finally(() => { if (alive) setLoading(false) })
    return () => {
      alive = false
      if (dialog.open && typeof dialog.close === 'function') dialog.close()
      if (previous instanceof HTMLElement && previous.isConnected) previous.focus()
    }
  }, [fileId, offset])
  const plan = useMemo(() => snapshot && target ? locked ?? createRenamePlan(snapshot, target, newName, selectedMath) : null,
    [snapshot, target, newName, selectedMath, locked])
  const groups = useMemo(() => {
    const map = new Map<string, RenameOccurrence[]>()
    for (const hit of plan?.occurrences ?? []) {
      const group = map.get(hit.fileId)
      if (group) group.push(hit)
      else map.set(hit.fileId, [hit])
    }
    return [...map.entries()]
  }, [plan])
  const applyFile = async (id: string, hits: RenameOccurrence[]) => {
    if (!snapshot || !plan || pending || plan.problems.length || (plan.warnings.length && !acknowledged)) return
    setPending(true); setError('')
    try {
      await apply(snapshot, id, hits)
      setLocked(plan)
      setApplied(current => new Set([...current, id]))
    } catch (cause) {
      setError(`${s.failed} ${cause instanceof Error ? cause.message : String(cause)}`)
    } finally { setPending(false) }
  }
  return <dialog ref={ref} className="latex-dialog latex-dialog--wide latex-rename" aria-labelledby="latex-rename-title"
    onCancel={event => { event.preventDefault(); if (!pending) closeRef.current() }}>
    <header className="latex-dialog__header"><h2 id="latex-rename-title">{s.title}</h2>
      <button type="button" className="latex-dialog__close" onClick={close} disabled={pending} aria-label={s.close}>×</button></header>
    <div className="latex-dialog__body">
      {loading && <p role="status">{s.loading}</p>}
      {error && <p className="latex-dialog__error" role="alert">{s.error}: {error}</p>}
      {snapshot && !target && <p role="alert">{snapshot.problems.length ? snapshot.problems.map(item => problemText(item, s)).join(' ') : s.noTarget}</p>}
      {target && <>
        <p>{target.kind === 'math' ? s.mathScope : s.scope}</p>
        <div className="latex-dialog__row"><label className="latex-dialog__field">{s.oldName} · {s[target.kind]}
          <input value={target.name} readOnly /></label>
          <label className="latex-dialog__field">{s.newName}<input autoFocus value={newName} disabled={!!locked || pending}
            onChange={event => { setNewName(event.target.value); setAcknowledged(false) }} /></label></div>
        {plan?.mathCandidates && <fieldset className="latex-rename__warnings">
          <legend>{s.mathCandidates}</legend>
          <ul>{plan.mathCandidates.map(hit => <li key={hit.from}><label>
            <input type="checkbox" checked={selectedMath.has(hit.from)} disabled={!!locked || pending}
              onChange={event => {
                const checked = event.target.checked
                setSelectedMath(current => {
                  const selected = new Set(current)
                  if (checked) selected.add(hit.from)
                  else selected.delete(hit.from)
                  return selected
                })
              }} />
            <span>{hit.line}:{hit.column} · <code>{hit.before.slice(0, hit.previewOffset)}<strong>{hit.expected}</strong>{hit.before.slice(hit.previewOffset + hit.expected.length)}</code></span>
          </label></li>)}</ul>
        </fieldset>}
        {plan && newName && plan.problems.length > 0 && <ul className="latex-rename__problems" role="alert">{plan.problems.map(item => <li key={item}>{problemText(item, s)}</li>)}</ul>}
        {plan && plan.warnings.length > 0 && <div className="latex-rename__warnings"><p>{s.warning}</p>
          <ul>{plan.warnings.map(item => <li key={item}>{item}</li>)}</ul>
          <label><input type="checkbox" checked={acknowledged} disabled={!!locked || pending} onChange={event => setAcknowledged(event.target.checked)} /> {s.acknowledge}</label></div>}
        {plan && newName && <>{target.kind !== 'math' && <p>{s.perFile}</p>}<p role="status">{s.count(groups.length, plan.occurrences.length)}</p>
          <div className="latex-rename__files">{groups.map(([id, hits]) => {
            const file = snapshot?.files.find(item => item.fileId === id)
            return <section key={id} className="latex-rename__file"><header><strong>{hits[0].path}</strong>
              {file?.dirty && <span>{s.unsaved}</span>}
              <button type="button" onClick={() => void applyFile(id, hits)} disabled={!!error || pending || applied.has(id) || !!plan.problems.length || (!!plan.warnings.length && !acknowledged)}>
                {applied.has(id) ? s.applied : s.apply}</button></header>
              <ol>{hits.map(hit => <li key={`${hit.from}:${hit.to}`}><div>{hit.line}:{hit.column} · {target.kind === 'math' ? s.math : `${hit.definition ? s.definition : s.reference} · ${hit.command}`}</div>
                <pre><span>{s.before}: </span>{hit.before}</pre><pre><span>{s.after}: </span>{hit.after}</pre></li>)}</ol></section>
          })}</div></>}
        {pending && <p role="status">{s.pending}</p>}
      </>}
    </div>
    <footer className="latex-dialog__footer"><button type="button" onClick={close} disabled={pending}>{s.close}</button></footer>
  </dialog>
}
