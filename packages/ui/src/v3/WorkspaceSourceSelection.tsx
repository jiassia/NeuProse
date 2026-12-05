import { useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { tV3Panel } from './i18n/strings-panel'
import type { WorkspaceNavigation } from './types'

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
    <summary>{tV3Panel(lang, 'selectedSourceQuestion')}</summary>
    <button type="button" disabled={disabled} onClick={() => void pick()}>{tV3Panel(lang, 'pickSourceFiles')}</button>
    {choices.map(path => <label key={path}>
      <input type="checkbox" checked={chosen.includes(path)} disabled={disabled}
        onChange={event => select(event.target.checked ? [...chosen, path] : chosen.filter(other => other !== path))} />
      {path}
    </label>)}
    <button type="button" disabled={disabled || !chosen.length || chosen.length > 20} onClick={async () => {
      setBusy(true)
      try {
        await navigation.onCreateSourceChat?.(folderId, chosen, tV3Panel(lang, 'selectedSourceQuestion'))
        close()
      } finally { setBusy(false) }
    }}>{tV3Panel(lang, 'newSourceChat')}</button>
  </details>
}
