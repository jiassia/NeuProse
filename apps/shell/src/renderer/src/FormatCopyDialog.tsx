import { useState } from 'react'
import { ModalDialog, tV3Panel } from '@neuprose/ui'
import type { HomeFormatReport } from '../../shared/home-format-copy'
import { useI18n } from './locale'

export function FormatCopyDialog({ root, path, onClose }: { root: string; path: string; onClose(): void }) {
  const { lang, t } = useI18n()
  const original = path.split('/').pop()!
  const stem = original.replace(/\.[^.]+$/, '')
  const formats = ['docx', 'md', 'tex'].filter(ext => ext !== original.toLowerCase().replace(/\.markdown$/, '.md').split('.').pop())
  const [output, setOutput] = useState(stem + '.' + formats[0])
  const [report, setReport] = useState<HomeFormatReport>()
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const change = (value: string) => { setOutput(value); setReport(undefined); setError('') }
  async function check() {
    setBusy(true); setError('')
    try { setReport(await window.aiOffice.formatCopy({ root, path, output: output.trim(), version: report?.version })) }
    catch (cause) { setError(String(cause)); setReport(undefined) }
    finally { setBusy(false) }
  }
  return <ModalDialog title={tV3Panel(lang, 'formatCopy')} size="sm" onClose={() => { if (!busy) onClose() }}
    footer={<><button type="button" className="as-v2-btn" disabled={busy} onClick={onClose}>{t('cancel')}</button>
      {report?.savedPath ? <button type="button" className="as-v2-btn is-primary" onClick={() => void window.aiOffice.openPath(report.savedPath!)}>{t('open')}</button>
        : <button type="button" className="as-v2-btn is-primary" disabled={busy || !output.trim()} onClick={() => void check()}>
          {report ? t('duplicate') : tV3Panel(lang, 'formatPreview')}</button>}</>}>
    <p>{path}</p>
    {!report?.savedPath && <fieldset disabled={busy}>
      <label>{tV3Panel(lang, 'formatOutput')} <input value={output} onChange={event => change(event.target.value)} /></label>
      <div>{formats.map(format => <button type="button" className="as-v2-btn" key={format}
        onClick={() => change((output.replace(/\.[^./\\]+$/, '') || stem) + '.' + format)}>{format.toUpperCase()}</button>)}</div>
    </fieldset>}
    {report && <div role="status">
      {report.savedPath && <p>{report.savedPath}</p>}
      <ul>{Object.entries(report.before).filter(([kind, count]) => count || report.after[kind]).map(([kind, count]) =>
        <li key={kind}>{kind} · {count} → {report.after[kind]}</li>)}</ul>
      {report.needsReview.map((note, i) => <p key={i}>{note}</p>)}
    </div>}
    {error && <p role="alert">{error}</p>}
  </ModalDialog>
}
