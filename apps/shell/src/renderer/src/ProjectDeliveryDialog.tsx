import { useEffect, useState } from 'react'
import { ModalDialog, tV3Panel } from '@neuprose/ui'
import type { HomeDeliveryResult } from '../../shared/home-delivery'
import { useI18n } from './locale'

export function ProjectDeliveryDialog({ root, paths, onClose }: {
  root: string; paths: string[]; onClose: () => void
}) {
  const { t, lang } = useI18n()
  const [name, setName] = useState(() => (paths[0]!.split('/').pop() ?? 'Delivery').replace(/\.[^./]+$/, '') + '.zip')
  const [preview, setPreview] = useState<HomeDeliveryResult>()
  const [busy, setBusy] = useState<'preview' | 'save' | null>('preview')
  const [error, setError] = useState('')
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
      .catch(reason => { if (current) setError(String(reason)) })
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
    } catch (reason) { setError(String(reason)) }
    finally { setBusy(null) }
  }
  const saved = preview?.savedPath
  return <ModalDialog title={tV3Panel(lang, 'deliveryPrepare')} size="sm" onClose={() => { if (busy !== 'save') onClose() }}
    footer={<>
      <button type="button" className="as-v2-btn" disabled={busy === 'save'} onClick={onClose}>{t('cancel')}</button>
      {saved ? <button type="button" className="as-v2-btn is-primary" onClick={() => void window.aiOffice.revealPath(saved)}>{t('revealInFolder')}</button>
        : unchecked || preview?.status === 'needs-review' || (error && !preview) ? <button type="button" className="as-v2-btn" disabled={!!busy} onClick={() => { setCheckedText(sourceText.trim()); setRound(i => i + 1) }}>{tV3Panel(lang, 'deliveryRecheck')}</button>
        : <button type="button" className="as-v2-btn is-primary" disabled={!!busy || preview?.status !== 'ready' || !name.trim()} onClick={() => void save()}>{tV3Panel(lang, 'deliveryCreate')}</button>}
    </>}>
    {saved ? <p role="status">{saved}</p> : <>
      <label>{tV3Panel(lang, 'deliveryName')}
        <input className="as-v2-input" value={name} disabled={busy === 'save'} onChange={e => setName(e.target.value)} />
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
      {preview?.issues.map(issue => <p role="alert" key={issue.path + issue.check} title={issue.message}>{issue.path} · {tV3Panel(lang,
        issue.check === 'changed-version' ? 'deliveryVersionChanged' : issue.check === 'invalid-reference-page' ? 'deliveryInvalidPage' : 'deliveryCannotOpen')}</p>)}
      {error && <p role="alert">{/EEXIST|already exists/i.test(error) ? t('conflictTitle') : error}</p>}
    </>}
  </ModalDialog>
}
