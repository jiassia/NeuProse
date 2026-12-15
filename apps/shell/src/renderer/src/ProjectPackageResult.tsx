import { useState } from 'react'
import { tV3Panel } from '@neuprose/ui'
import { useI18n } from './locale'
import './project-dialog-fields.css'

export function ProjectPackageResult({ path, kind }: { path: string; kind: 'deliverySaved' | 'handoffSaved' }) {
  const { lang } = useI18n()
  const [expanded, setExpanded] = useState(false)
  const split = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1
  return <div className="package-result">
    <strong>{tV3Panel(lang, kind)}</strong>
    <p role="status"><span hidden={!expanded}>{path.slice(0, split)}</span>{path.slice(split)}</p>
    {split > 0 && <button type="button" className="as-v2-btn as-v2-btn--sm" aria-expanded={expanded}
      onClick={() => setExpanded(!expanded)}>
      {tV3Panel(lang, expanded ? 'packageHideLocation' : 'packageLocation')}
    </button>}
  </div>
}
