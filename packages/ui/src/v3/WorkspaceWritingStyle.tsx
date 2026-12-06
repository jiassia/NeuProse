import type { Lang } from '@neuprose/i18n'
import type { AgentWorkspaceProjection, AgentUiCommand } from '../../../agent-runtime/src/ui-contracts'
import { tV3Panel } from './i18n/strings-panel'
import { Dropdown } from '../dropdown'

type Command = Extract<AgentUiCommand, { type: 'workspace.style' }>
export function WorkspaceWritingStyle({ folder, lang, apply }: {
  folder: AgentWorkspaceProjection; lang: Lang; apply: (command: Command) => void
}) {
  const state = folder.writingStyles
  const selected = state?.profiles.find(style => style.name === state.active)
  const base = { type: 'workspace.style' as const, projectWorkspaceId: folder.projectWorkspaceId, previous: state?.revision ?? '' }
  return <details className="ai-v3-workspace-facts">
    <summary>{tV3Panel(lang, 'writingStyle')}{selected ? ' · ' + selected.name : ''}</summary>
    <label>{tV3Panel(lang, 'writingStyle')}
      <Dropdown ariaLabel={tV3Panel(lang, 'writingStyle')} value={selected?.name ?? ''}
        onPick={name => { if (name !== (selected?.name ?? '')) apply({ ...base, action: 'activate', name }) }} options={[
          { value: '', label: tV3Panel(lang, 'noWritingStyle') },
          ...(state?.profiles ?? []).map(style => ({ value: style.name, label: style.name })),
        ]} />
    </label>
    <form key={state?.revision ?? ''} onSubmit={event => {
      event.preventDefault()
      const data = new FormData(event.currentTarget)
      const name = String(data.get('name') ?? '').trim(), rules = String(data.get('rules') ?? '').trim()
      if (name && rules) apply({ ...base, action: 'save', name, rules })
    }}>
      <label>{tV3Panel(lang, 'writingStyleName')}<input name="name" required maxLength={80} defaultValue={selected?.name ?? ''} /></label>
      <label>{tV3Panel(lang, 'writingStyleRules')}<textarea name="rules" required rows={3} maxLength={3000} defaultValue={selected?.rules ?? ''} /></label>
      <button type="submit">{tV3Panel(lang, 'confirmFact')}</button>
      {selected && <button type="button" onClick={() => apply({ ...base, action: 'remove', name: selected.name })}>{tV3Panel(lang, 'removeWritingStyle')}</button>}
    </form>
  </details>
}
