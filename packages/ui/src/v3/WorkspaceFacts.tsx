import React, { useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { workspaceFactSourceKey, type AgentWorkspaceFact, type AgentWorkspaceProjection } from '../../../agent-runtime/src/ui-contracts'
import type { WorkspaceNavigation } from './types'
import { tV3Panel } from './i18n/strings-panel'
import { Dropdown, type DropdownOption } from '../dropdown'
import { DisclosureSummary } from './WorkspaceDisclosure'

const STORY_KINDS = ['character', 'relationship', 'place', 'event'] as const

/** Uncontrolled-form adapter: the surrounding `<form>` is re-keyed per fact revision, which
 * remounts this field and resets the pick; the hidden input keeps `FormData.get('source')`. */
function FactSourceField({ ariaLabel, options }: {
  ariaLabel: string
  options: ReadonlyArray<DropdownOption>
}) {
  const [source, setSource] = useState('')
  return <>
    <Dropdown ariaLabel={ariaLabel} value={source} onPick={setSource} options={options} />
    <input type="hidden" name="source" value={source} />
  </>
}

export function WorkspaceFacts({ folder, navigation, lang }: {
  folder: AgentWorkspaceProjection
  navigation: WorkspaceNavigation
  lang: Lang
}) {
  const [editing, setEditing] = useState('')
  const [storyKind, setStoryKind] = useState<AgentWorkspaceFact['storyKind']>()
  const [draftLabel, setDraftLabel] = useState<{ revision: string; name: string }>()
  const fact = folder.facts?.find(item => item.label === editing)
  const canRename = fact?.storyKind === 'character' && storyKind === 'character'
  const labelText = canRename && draftLabel?.revision === fact?.revision ? draftLabel?.name : fact?.label
  const newLabel = canRename ? labelText?.trim().normalize('NFC') : undefined
  const renaming = !!newLabel && fact?.label !== newLabel
  const orderedFacts = [...folder.facts ?? []].sort((a, b) => (a.storyOrder ?? Infinity) - (b.storyOrder ?? Infinity))
  const sources = new Map((navigation.factSources ?? []).map(file => [workspaceFactSourceKey(file), file]))
  const projectWorkspaceId = folder.projectWorkspaceId
  return (
    <details className="ai-v3-workspace-facts">
      <DisclosureSummary icon="book" label={tV3Panel(lang, 'folderFacts')} count={folder.facts?.length ?? 0} />
      <div className="ai-v3-disclosure-body">
      <label>{tV3Panel(lang, 'folderFacts')}
        <Dropdown ariaLabel={tV3Panel(lang, 'folderFacts')} value={fact?.label ?? ''} onPick={label => {
          if (label === (fact?.label ?? '')) return
          setEditing(label); setDraftLabel(undefined); setStoryKind(folder.facts?.find(item => item.label === label)?.storyKind)
        }} options={[
          { value: '', label: tV3Panel(lang, 'newFact') },
          ...orderedFacts.map(item => ({ value: item.label, label: `${item.storyOrder ? `${item.storyOrder} · ` : ''}${item.label}` })),
        ]} />
      </label>
      {fact?.passages?.some(passage => passage.revision !== fact.revision) && <div role="status" className="ai-v3-disclosure-note">
        <strong>{tV3Panel(lang, 'reviewPending')}</strong>
        <ul>{fact.passages.filter(passage => passage.revision !== fact.revision).map(passage =>
          <li key={JSON.stringify([passage.path, passage.offset])}>{passage.path} · ¶ {passage.paragraphs.join(', ')}</li>)}</ul>
      </div>}
      <form key={fact?.revision ?? String(folder.facts?.length ?? 0)} onSubmit={event => {
        event.preventDefault()
        const data = new FormData(event.currentTarget)
        const label = fact?.label ?? String(data.get('label') ?? '').trim()
        const value = String(data.get('value') ?? '').trim()
        if (!label || !value || (canRename && !newLabel)) return
        const appliesTo = String(data.get('appliesTo') ?? '').trim()
        const exceptions = String(data.get('exceptions') ?? '').trim()
        const sourceKey = String(data.get('source') ?? '')
        const order = String(data.get('storyOrder') ?? '')
        navigation.onFact?.({ type: 'workspace.fact', projectWorkspaceId, label, value, ...(renaming ? { newLabel } : {}),
          ...(storyKind ? { storyKind } : {}), ...(storyKind === 'event' && order ? { storyOrder: Number(order) } : {}),
          previous: fact?.revision ?? '', ...(exceptions ? { exceptions } : {}), ...(appliesTo ? { appliesTo } : {}), ...(sourceKey ? { sourceKey } : {}) })
      }}>
        <label>{tV3Panel(lang, 'storyKind')}<Dropdown ariaLabel={tV3Panel(lang, 'storyKind')} value={storyKind ?? ''}
          onPick={kind => setStoryKind(kind || undefined)} options={[
            { value: '', label: tV3Panel(lang, 'folderFacts') },
            ...STORY_KINDS.map(kind => ({ value: kind, label: tV3Panel(lang, kind) })),
          ]} /></label>
        {storyKind === 'event' && <label>{tV3Panel(lang, 'storyOrder')}<input className="as-v2-input as-v2-input--compact" name="storyOrder" type="number" min={1} max={1000000} step={1} defaultValue={fact?.storyOrder ?? ''} /></label>}
        <label>{tV3Panel(lang, 'factLabel')}<input className="as-v2-input as-v2-input--compact" name="label" readOnly={!!fact && !canRename} value={labelText} required maxLength={120}
          onChange={event => { if (fact) setDraftLabel({ revision: fact.revision, name: event.target.value }) }} /></label>
        {renaming && fact && <div role="status" className="ai-v3-disclosure-note" data-testid="character-rename-preview">
          <strong>{fact.label} → {newLabel}</strong>
          <div>{tV3Panel(lang, 'linkedPassages')} ({fact.passages?.reduce((n, p) => n + p.paragraphs.length, 0) ?? 0})</div>
          <ul>{fact.passages?.map(p => <li key={JSON.stringify([p.path, p.offset])}>{p.path} · ¶ {p.paragraphs.join(', ')}</li>)}</ul>
        </div>}
        <label>{tV3Panel(lang, 'factValue')}<textarea className="as-v2-input as-v2-input--compact" name="value" defaultValue={fact?.value ?? ''} rows={2} required maxLength={600} /></label>
        <label>{tV3Panel(lang, 'factAppliesTo')}<input className="as-v2-input as-v2-input--compact" name="appliesTo" defaultValue={fact?.appliesTo ?? ''} maxLength={240} /></label>
        <label>{tV3Panel(lang, 'factExceptions')}<textarea className="as-v2-input as-v2-input--compact" name="exceptions" defaultValue={fact?.exceptions ?? ''} rows={2} maxLength={6000} /></label>
        <label>{tV3Panel(lang, 'factSource')}
          <FactSourceField ariaLabel={tV3Panel(lang, 'factSource')} options={[
            { value: '', label: fact?.source ? [fact.source.path, fact.source.anchor, fact.source.version.slice(0, 18)].filter(Boolean).join(' · ') : tV3Panel(lang, 'manualFact') },
            ...[...sources].map(([key, file]) => ({ value: key, label: [file.name, file.anchor, file.version.slice(0, 18)].filter(Boolean).join(' · ') })),
          ]} />
        </label>
        <div className="ai-v3-disclosure-actions">
          {fact && <button type="button" className="as-v2-btn as-v2-btn--sm is-danger-subtle" disabled={navigation.pending} onClick={() => navigation.onFact?.({
            type: 'workspace.fact', projectWorkspaceId, label: fact.label, previous: fact.revision,
          })}>{tV3Panel(lang, 'removeFact')}</button>}
          <button type="submit" className="as-v2-btn as-v2-btn--sm is-primary" disabled={navigation.pending}>{tV3Panel(lang, 'confirmFact')}</button>
        </div>
      </form>
      </div>
    </details>
  )
}
