import { useEffect, useState } from 'react'
import { ModalDialog, tV3Panel } from '@neuprose/ui'
import type { HomeDeliveryResult } from '../../shared/home-delivery'
import { useI18n } from './locale'
import { ProjectPackageResult } from './ProjectPackageResult'

export function ProjectDeliveryDialog({ root, paths, onClose }: {
  root: string; paths: string[]; onClose: () => void
}) {
  const { t, lang } = useI18n()
  const [name, setName] = useState(() => (paths[0]!.split('/').pop() ?? 'Delivery').replace(/\.[^./]+$/, '') + '.zip')
  const [preview, setPreview] = useState<HomeDeliveryResult>()
  const [busy, setBusy] = useState<'preview' | 'save' | null>('preview')
  const [error, setError] = useState<'deliveryCheckFailed' | 'deliveryPageNumber' | 'deliveryBadName' |
    'deliveryMissingFolder' | 'packageWriteFailed' | 'conflict' | ''>('')
  const [sourceText, setSourceText] = useState('')
  const [checkedText, setCheckedText] = useState('')
  const unchecked = sourceText.trim() !== checkedText
  const [round, setRound] = useState(0)
  useEffect(() => {
    let current = true
    setBusy('preview')
    setPreview(undefined)
    setError('')
    const references = checkedText.split(/\r?\n/).filter(line => line.trim()).map(line => {
      const [path, ...page] = line.split('|')
      return { path: path!.trim(), ...(page.length ? { page: Number(page.join('|').trim()) } : {}) }
    })
    void window.aiOffice.prepareDelivery({ mode: 'preview', root, files: paths.map(path => ({ path })), references })
      .then(data => { if (current) setPreview(data) })
      .catch(reason => { if (current) setError(/positive PDF reference page/i.test(String(reason)) ? 'deliveryPageNumber' : 'deliveryCheckFailed') })
      .finally(() => { if (current) setBusy(null) })
    return () => { current = false }
  }, [root, paths, checkedText, round])
  const save = async () => {
    if (!preview || preview.status !== 'ready' || busy || unchecked) return
    setBusy('save')
    setError('')
    try {
      setPreview(await window.aiOffice.prepareDelivery({ mode: 'create', root, rootVersion: preview.rootVersion,
        files: preview.files.map(({ path, version }) => ({ path, version })),
        references: preview.references.map(({ path, version, page }) => ({ path, version, ...(page ? { page } : {}) })), output: name.trim() }))
    } catch (reason) {
      // IPC errors may contain absolute paths and internal temporary filenames.
      const message = String(reason)
      if (/EEXIST|already exists/i.test(message)) setError('conflict')
      else if (/ENOENT|ENOTDIR/.test(message)) setError('deliveryMissingFolder')
      else if (/ZIP (output )?filename/i.test(message)) setError('deliveryBadName')
      else if (/workspace changed|workspace folder/i.test(message)) {
        setPreview(undefined)
        setError('deliveryCheckFailed')
      } else setError('packageWriteFailed')
    }
    finally { setBusy(null) }
  }
  const saved = preview?.savedPath
  return <ModalDialog title={tV3Panel(lang, 'deliveryPrepare')} size="sm" onClose={() => { if (busy !== 'save') onClose() }}
    footer={<>
      <button type="button" className="as-v2-btn" disabled={busy === 'save'} onClick={onClose}>{saved ? tV3Panel(lang, 'packageDone') : t('cancel')}</button>
      {saved ? <button type="button" className="as-v2-btn is-primary" onClick={() => void window.aiOffice.revealPath(saved)}>{t('revealInFolder')}</button>
        : unchecked || preview?.status === 'needs-review' || (error && !preview) ? <button type="button" className="as-v2-btn" disabled={!!busy} onClick={() => { setCheckedText(sourceText.trim()); setRound(i => i + 1) }}>{tV3Panel(lang, 'deliveryRecheck')}</button>
        : <button type="button" className="as-v2-btn is-primary" disabled={!!busy || preview?.status !== 'ready' || !name.trim()} onClick={() => void save()}>{tV3Panel(lang, 'deliveryCreate')}</button>}
    </>}>
    {saved ? <ProjectPackageResult path={saved} kind="deliverySaved" /> : <>
      <label>{tV3Panel(lang, 'deliveryName')}
        <input className="as-v2-input" value={name} disabled={busy === 'save'} onChange={e => {
          setName(e.target.value)
          if (preview) setError('')
        }} />
      </label>
      <details>
        <summary>{tV3Panel(lang, 'factSource')}</summary>
        <label>{tV3Panel(lang, 'deliverySourceLines')}
          <textarea className="as-v2-input" rows={2} value={sourceText} disabled={busy === 'save'} onChange={e => setSourceText(e.target.value)} />
        </label>
      </details>
      <ul className="modal-file-list">
        {paths.map(path => {
          const file = preview?.files.find(item => item.path === path)
          return <li key={path}>{path}{file && <small title={file.version}> · {file.bytes.toLocaleString()} B · {file.version.slice(5, 17)}
            {file.vbaProject && ' · VBA'}
            {(!!file.charts || !!file.externalLinks) && <> · {tV3Panel(lang, 'deliveryWorkbookObjects')} {file.charts ?? 0} / {file.externalLinks ?? 0}</>}
            {typeof file.pendingWordThreads === 'number' && <> · {tV3Panel(lang, 'deliveryWordThreads')} {file.pendingWordThreads}</>}</small>}</li>
        })}
      </ul>
      {preview?.issues.map(issue => <p role="alert" key={issue.path + issue.check}>{issue.path} · {tV3Panel(lang,
        issue.check === 'page-requires-pdf' ? 'deliveryPageRequiresPdf' :
        issue.check === 'changed-version' ? 'deliveryVersionChanged' : issue.check === 'invalid-reference-page' ? 'deliveryInvalidPage' : 'deliveryCannotOpen')}</p>)}
      {error && <p role="alert">{error === 'conflict' ? t('conflictTitle') : tV3Panel(lang, error)}</p>}
    </>}
  </ModalDialog>
}
