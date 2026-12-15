import { useEffect, useState } from 'react'
import { Dropdown, ModalDialog, tV3Panel } from '@neuprose/ui'
import { ProjectPackageResult } from './ProjectPackageResult'
import type { ContinuityCatalog, ContinuityImportResult } from '../../shared/project-continuity'
import { useI18n } from './locale'
import './project-dialog-fields.css'

export function continuationLabels(lang: string) {
  if (lang === 'zh-TW') return {
    export: '匯出接續包', import: '匯入接續包', source: '選擇會話', brief: '包含工作區寫作要求',
    paths: '要攜帶的已儲存檔案，每行一個專案相對路徑', missing: '請先開啟已登記的專案資料夾。',
    empty: '此專案還沒有可匯出的會話。', pick: '選擇接續包', destination: '匯入到',
    copy: '新建獨立副本（選擇空資料夾）', open: '開啟接續會話',
    local: '此接續包供離線轉移。AI 續寫使用目前裝置的模型設定。',
    scope: '接續包包含所選會話中的使用者及助理文字，以及這裡列出的檔案。請確認其中的內容可以分享。',
    briefConflict: '保留了本機寫作要求。匯入的要求可在接續會話的參考資料中使用。',
    fileMissing: '匯入後已遺失', fileChanged: '匯入後已變更',
  }
  if (lang === 'zh') return {
    export: '导出接续包', import: '导入接续包', source: '选择会话', brief: '包含工作区写作要求',
    paths: '要携带的已保存文件，每行一个项目相对路径', missing: '请先打开已登记的项目文件夹。',
    empty: '此项目还没有可导出的会话。', pick: '选择接续包', destination: '导入到',
    copy: '新建独立副本（选择空文件夹）', open: '打开接续会话',
    local: '此接续包用于离线转移。AI 续写使用当前设备的模型配置。',
    scope: '接续包包含所选会话中的用户及助手文字，以及这里列出的文件。请确认其中的内容可以分享。',
    briefConflict: '已保留本地写作要求。导入的要求可在接续会话的参考资料中使用。',
    fileMissing: '导入后已丢失', fileChanged: '导入后已修改',
  }
  return {
    export: 'Export continuation', import: 'Import continuation', source: 'Choose a conversation', brief: 'Include the workspace writing brief',
    paths: 'Saved files to include, one project-relative path per line', missing: 'Open a registered project folder first.',
    empty: 'This project has no conversations to export.', pick: 'Select package', destination: 'Import into',
    copy: 'Create an independent copy (choose an empty folder)', open: 'Open continued conversation',
    local: 'Transfer this package offline. AI writing uses the model configured on this device.',
    scope: 'The package includes user and assistant text from the chosen conversation and the files listed here. Check that you can share the contents.',
    briefConflict: 'The local writing brief was preserved. The imported brief is available as a conversation reference.',
    fileMissing: 'Missing since import', fileChanged: 'Changed since import',
  }
}

export type ContinuityDialogMode = { mode: 'import' } | { mode: 'export'; root: string; paths: string[] }

export function ProjectContinuityDialog({ request, onClose, onOpen }: {
  request: ContinuityDialogMode
  onClose(): void
  onOpen(result: ContinuityImportResult): Promise<void>
}) {
  const { t, lang } = useI18n()
  const labels = continuationLabels(lang)
  const [catalog, setCatalog] = useState<ContinuityCatalog>()
  const [selected, setSelected] = useState('')
  const [files, setFiles] = useState(request.mode === 'export' ? request.paths.join('\n') : '')
  const [includeBrief, setIncludeBrief] = useState(false)
  const [savedPath, setSavedPath] = useState<string>()
  const [result, setResult] = useState<ContinuityImportResult>()
  const [busy, setBusy] = useState(true)
  const [error, setError] = useState<'handoffReadFailed' | 'handoffLoadFailed' | 'packageWriteFailed' | 'conflict' | ''>('')
  const exporting = request.mode === 'export'

  useEffect(() => {
    let active = true
    void window.aiOffice.continuityCatalog(request.mode === 'export' ? request.root : undefined)
      .then(next => { if (active) setCatalog(next) })
      .catch(() => { if (active) setError('handoffLoadFailed') })
      .finally(() => { if (active) setBusy(false) })
    return () => { active = false }
  }, [request])

  const submit = async () => {
    if (!selected || busy) return
    setBusy(true)
    setError('')
    try {
      if (result) {
        await onOpen(result)
      } else if (exporting && catalog?.source) {
        const path = await window.aiOffice.continuityExport({
          projectWorkspaceId: catalog.source.projectWorkspaceId,
          conversationId: selected,
          files: files.split(/\r?\n/).map(line => line.trim()).filter(Boolean),
          includeBrief,
        })
        if (path) setSavedPath(path)
      } else if (!exporting) {
        const imported = await window.aiOffice.continuityImport(selected === 'copy' ? { mode: 'copy' } : { mode: 'existing', projectWorkspaceId: selected })
        if (imported) setResult(imported)
      }
    } catch (reason) {
      setError(/EEXIST|already exists/i.test(String(reason)) ? 'conflict'
        : result ? 'handoffLoadFailed' : exporting ? 'packageWriteFailed' : 'handoffReadFailed')
    } finally {
      setBusy(false)
    }
  }

  return <ModalDialog title={exporting ? labels.export : labels.import} size="sm" onClose={() => { if (!busy) onClose() }}
    footer={<>
      <button type="button" className="as-v2-btn" disabled={busy} onClick={onClose}>{savedPath || result ? tV3Panel(lang, 'packageDone') : t('cancel')}</button>
      {savedPath
        ? <button type="button" className="as-v2-btn is-primary" onClick={() => void window.aiOffice.revealPath(savedPath)}>{t('revealInFolder')}</button>
        : <button type="button" className="as-v2-btn is-primary" disabled={busy || !selected} onClick={() => void submit()}>
            {result ? labels.open : exporting ? labels.export : labels.pick}
          </button>}
    </>}>
    <div className="continuity-fields">
      {savedPath ? <ProjectPackageResult path={savedPath} kind="handoffSaved" /> : result ? <>
        <p role="status">{result.workspace.directory}</p>
        {result.files.length > 0 && <ul className="modal-file-list">
          {result.files.map(file => <li key={file.originalPath} title={file.version}>
            {file.originalPath === file.path ? file.path : file.originalPath + ' → ' + file.path}
          </li>)}
        </ul>}
        {result.briefConflict && <p>{labels.briefConflict}</p>}
        {result.unavailableFiles?.map(file => <p role="alert" key={file.path}>
          {file.path} · {file.reason === 'missing' ? labels.fileMissing : labels.fileChanged}
        </p>)}
      </> : exporting ? catalog?.source ? <>
        <div className="continuity-field"><span aria-hidden="true">{labels.source}</span>
          <Dropdown className="continuity-dropdown" ariaLabel={labels.source} disabled={busy} value={selected} onPick={setSelected}
            options={[
              { value: '', label: catalog.source.conversations.length ? labels.source : labels.empty },
              ...catalog.source.conversations.map(item => ({ value: item.id, label: item.title })),
            ]} />
        </div>
        <label>{labels.paths}
          <textarea className="as-v2-input" rows={4} value={files} disabled={busy} onChange={event => setFiles(event.target.value)} />
        </label>
        {catalog.source.hasBrief && <label>
          <input type="checkbox" checked={includeBrief} disabled={busy} onChange={event => setIncludeBrief(event.target.checked)} /> {labels.brief}
        </label>}
        <p>{labels.scope}</p>
      </> : catalog && <p>{labels.missing}</p> : catalog && <div className="continuity-field"><span aria-hidden="true">{labels.destination}</span>
        <Dropdown className="continuity-dropdown" ariaLabel={labels.destination} disabled={busy} value={selected} onPick={setSelected}
          options={[
            { value: '', label: labels.destination },
            ...catalog.workspaces.map(item => ({ value: item.projectWorkspaceId, label: `${item.name} — ${item.directory}` })),
            { value: 'copy', label: labels.copy },
          ]} />
      </div>}
      <p>{labels.local}</p>
      {error && <p role="alert">{error === 'conflict' ? t('conflictTitle') : tV3Panel(lang, error)}</p>}
    </div>
  </ModalDialog>
}
