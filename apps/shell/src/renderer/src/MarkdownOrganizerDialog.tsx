import { useState } from 'react'
import { Dropdown, ModalDialog } from '@neuprose/ui'
import type { MarkdownOrganizerPreview, MarkdownOrganizerRequest } from '../../shared/markdown-organizer'
import { useI18n } from './locale'
import './project-dialog-fields.css'

export function markdownOrganizerLabels(lang: string) {
  if (lang === 'zh-TW') return {
    merge: '合併為稿件', split: '拆為章節', paths: '已儲存的 Markdown 檔案（依順序每行一個相對路徑）',
    directory: '成果子資料夾（留空則使用工作區根目錄）', name: '新稿件名稱', level: '章節標題層級',
    preview: '預覽', save: '建立檔案', undo: '撤回建立', undone: '已移除這次建立的檔案。',
    links: '已調整的連結數', changed: '來源或目標已改變，請檢查新預覽。',
    conflicts: '可能需要調整的項目',
  }
  if (lang === 'zh') return {
    merge: '合并为稿件', split: '拆为章节', paths: '已保存的 Markdown 文件（按顺序每行一个相对路径）',
    directory: '成果子文件夹（留空则使用工作区根目录）', name: '新稿件名称', level: '章节标题级别',
    preview: '预览', save: '创建文件', undo: '撤回创建', undone: '已移除本次创建的文件。',
    links: '已调整的链接数', changed: '来源或目标已变化，请检查新预览。',
    conflicts: '可能需要调整的事项',
  }
  return {
    merge: 'Merge draft', split: 'Split into chapters', paths: 'Saved Markdown files in order, one relative path per line',
    directory: 'Output subfolder (leave blank for the workspace root)', name: 'New draft filename', level: 'Chapter heading level',
    preview: 'Preview', save: 'Create files', undo: 'Undo creation', undone: 'Removed the generated files.',
    links: 'Links updated', changed: 'A source or destination changed. Review the new preview.',
    conflicts: 'Items to review',
  }
}

export function MarkdownOrganizerDialog({ root, paths, onClose }: { root: string; paths: string[]; onClose(): void }) {
  const { t, lang } = useI18n()
  const labels = markdownOrganizerLabels(lang)
  const mode = paths.length === 1 ? 'split' : 'merge'
  const [sources, setSources] = useState(paths.join('\n'))
  const [directory, setDirectory] = useState('')
  const [name, setName] = useState('merged.md')
  const [level, setLevel] = useState(2)
  const [preview, setPreview] = useState<MarkdownOrganizerPreview>()
  const [saved, setSaved] = useState<{ token: string; paths: string[] }>()
  const [busy, setBusy] = useState(false)
  const [notice, setNotice] = useState('')
  const [error, setError] = useState('')
  const input: MarkdownOrganizerRequest = {
    root, mode, directory: directory.trim(), name: name.trim(), level,
    files: sources.split(/\r?\n/).map(value => value.trim()).filter(Boolean),
  }
  const invalidate = () => { setPreview(undefined); setError(''); setNotice('') }
  const run = async (stage: 'preview' | 'save' | 'undo') => {
    setBusy(true)
    setError('')
    setNotice('')
    try {
      const response = await window.aiOffice.organizeMarkdown(stage === 'undo' ? { stage, token: saved!.token }
        : stage === 'save' ? { stage, token: preview!.token, input } : { stage, input })
      if (response.status === 'saved') setSaved(response)
      else if (response.status === 'preview') {
        setPreview(response.preview)
        if (stage === 'save') setNotice(labels.changed)
      } else {
        setSaved(undefined)
        setPreview(undefined)
        setNotice(labels.undone)
      }
    } catch (reason) {
      setError(String(reason))
    } finally {
      setBusy(false)
    }
  }
  return <ModalDialog title={labels[mode]} size="sm" onClose={() => { if (!busy) onClose() }}
    footer={<>
      <button type="button" className="as-v2-btn" disabled={busy} onClick={onClose}>{t('cancel')}</button>
      {saved ? <button type="button" className="as-v2-btn" disabled={busy} onClick={() => void run('undo')}>{labels.undo}</button>
        : <>
          <button type="button" className="as-v2-btn" disabled={busy} onClick={() => void run('preview')}>{labels.preview}</button>
          <button type="button" className="as-v2-btn is-primary" disabled={busy || !preview?.canSave} onClick={() => void run('save')}>{labels.save}</button>
        </>}
    </>}>
    <div className="markdown-organizer-fields">
      {saved ? <ul className="modal-file-list">
        {saved.paths.map(path => <li key={path}>
          <button type="button" className="as-v2-btn" onClick={() => void window.aiOffice.openPath(root + '/' + path)}>{path}</button>
        </li>)}
      </ul> : <>
        <label>{labels.paths}
          <textarea className="as-v2-input" rows={mode === 'split' ? 1 : 3} value={sources} disabled={busy}
            onChange={event => { setSources(event.target.value); invalidate() }} />
        </label>
        <label>{labels.directory}
          <input className="as-v2-input" value={directory} disabled={busy} onChange={event => { setDirectory(event.target.value); invalidate() }} />
        </label>
        {mode === 'merge' ? <label>{labels.name}
          <input className="as-v2-input" value={name} disabled={busy} onChange={event => { setName(event.target.value); invalidate() }} />
        </label> : <div className="markdown-organizer-field"><span aria-hidden="true">{labels.level}</span>
          <Dropdown className="markdown-organizer-dropdown" ariaLabel={labels.level} value={String(level)} disabled={busy}
            onPick={value => { setLevel(Number(value)); invalidate() }}
            options={[1, 2, 3, 4, 5, 6].map(depth => ({ value: String(depth), label: `H${depth}` }))} />
        </div>}
        {preview && <>
          <p>{labels.links} · {preview.linkChanges}</p>
          {preview.outputs.map(output => <details key={output.path}>
            <summary>{output.path} · {output.sources.join(', ')}</summary>
            <pre className="markdown-organizer-sample">{output.sample}</pre>
          </details>)}
          {preview.issues.length > 0 && <details open>
            <summary>{labels.conflicts}</summary>
            <ul className="modal-file-list">
              {preview.issues.map((issue, index) => <li key={index}>{issue.path} · {issue.detail}</li>)}
            </ul>
          </details>}
        </>}
      </>}
      {notice && <p role="status">{notice}</p>}
      {error && <p role="alert">{error}</p>}
    </div>
  </ModalDialog>
}
