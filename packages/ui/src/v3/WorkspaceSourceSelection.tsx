import { useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'
import type { WorkspaceNavigation } from './types'
import { V2Icon } from '../v2-sprite'
import { DisclosureSummary } from './WorkspaceDisclosure'
export function WorkspaceSourceSelection({ folderId, current, navigation, lang, close }: {
  folderId: string; current: string[]; navigation: WorkspaceNavigation; lang: Lang; close: () => void
}) {
  const [choices, setChoices] = useState(current)
  const [chosen, select] = useState(current)
  const [busy, setBusy] = useState(false)
  const disabled = navigation.pending || busy
  async function pick() {
    setBusy(true)
    try {
      const paths = await navigation.onPickSourcePaths?.(folderId) ?? []
      setChoices(all => [...new Set([...all, ...paths])])
      select(all => [...new Set([...all, ...paths])])
    } finally { setBusy(false) }
  }
  return <details className="ai-v3-workspace-facts" data-testid="source-question-setup">
    <DisclosureSummary icon="question" label={tV3Panel(lang, 'selectedSourceQuestion')} />
    <div className="ai-v3-disclosure-body">
      <button type="button" className="as-v2-btn as-v2-btn--sm" disabled={disabled} onClick={() => void pick()}>
        <V2Icon name="file-plus" size={14} aria-hidden="true" />
        {tV3Panel(lang, 'pickSourceFiles')}
      </button>
      {choices.length > 0 && <div className="ai-v3-disclosure-checks">
        {choices.map(path => <label key={path} className="as-v2-check as-v2-check--form">
          <input type="checkbox" checked={chosen.includes(path)} disabled={disabled}
            onChange={event => select(event.target.checked ? [...chosen, path] : chosen.filter(other => other !== path))} />
          <span className="as-v2-check-box" aria-hidden="true"><V2Icon name="check" size={11} /></span>
          <span className="ai-v3-check-text">{path}</span>
        </label>)}
      </div>}
      <div className="ai-v3-disclosure-actions">
        <button type="button" className="as-v2-btn as-v2-btn--sm is-primary" disabled={disabled || !chosen.length || chosen.length > 20} onClick={async () => {
          setBusy(true)
          try {
            await navigation.onCreateSourceChat?.(folderId, chosen, tV3Panel(lang, 'selectedSourceQuestion'))
            close()
          } finally { setBusy(false) }
        }}>{tV3Panel(lang, 'newSourceChat')}</button>
      </div>
    </div>
  </details>
}
