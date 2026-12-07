import React, { useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import type { AgentWorkspaceReview } from '../../../agent-runtime/src/ui-contracts'
import { tV3Panel } from './i18n/strings-panel'
import type { WorkspaceNavigation } from './types'
import { DisclosureSummary } from './WorkspaceDisclosure'

const states = { accepted: 'reviewAccepted', rejected: 'reviewRejected', pending: 'reviewPending', applying: 'reviewApplying', restoring: 'reviewApplying', restored: 'reviewRestored' } as const

function ReviewItem({ item, onReview, lang }: {
  item: AgentWorkspaceReview; onReview: NonNullable<WorkspaceNavigation['onReview']>; lang: Lang
}) {
  const [edited, setEdited] = useState<string>()
  const command = { id: item.id, revision: item.revision }
  return <details className="ai-v3-workspace-review-item">
    <DisclosureSummary label={item.path} meta={tV3Panel(lang, states[item.status])} />
    <div className="ai-v3-disclosure-body">
    <button type="button" className="as-v2-btn as-v2-btn--sm is-ghost ai-v3-review-open" onClick={() => onReview({ ...command, action: 'open' })}>{item.path}</button>
    <p>{item.reason}</p>
    {item.origin && <blockquote title={item.origin.version}>
      <cite>{item.origin.path} #{item.origin.commentId} · {item.origin.author} {item.origin.date}</cite>
      <p>{item.origin.text}</p>
    </blockquote>}
    <label>{tV3Panel(lang, 'reviewBefore')}<textarea className="as-v2-input as-v2-input--compact" rows={2} readOnly value={item.before} /></label>
    <label>{tV3Panel(lang, 'reviewAfter')}<textarea className="as-v2-input as-v2-input--compact" rows={3} maxLength={8000}
      readOnly={item.status !== 'pending'} value={(item.status === 'pending' ? edited : item.replacement) ?? item.proposal}
      onChange={event => setEdited(event.target.value)} /></label>
    {(item.status === 'accepted' || item.status === 'restoring') &&
      <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={() => onReview({ ...command, action: 'restore' })}>{tV3Panel(lang, 'reviewRestore')}</button>}
    {(item.status === 'pending' || item.status === 'applying') && <div className="ai-v3-disclosure-actions">
      <button type="button" className="as-v2-btn as-v2-btn--sm is-primary" onClick={() => onReview({ ...command, action: 'accept',
        ...(edited === undefined ? {} : { replacement: item.proposal.includes('\r\n') ? edited.replace(/\r?\n/g, '\r\n') : edited }) })}>
        {tV3Panel(lang, 'reviewAccept')}
      </button>
      {item.status === 'pending' && <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={() => onReview({ ...command, action: 'reject' })}>
        {tV3Panel(lang, 'reviewReject')}
      </button>}
    </div>}
    </div>
  </details>
}

export function WorkspaceReviews({ items, onReview, lang }: {
  items: AgentWorkspaceReview[]; onReview: WorkspaceNavigation['onReview']; lang: Lang
}) {
  if (!items.length || !onReview) return null
  const byTask = new Map<string, AgentWorkspaceReview[]>()
  for (const item of items) {
    const group = byTask.get(item.runId)
    if (group) group.push(item)
    else byTask.set(item.runId, [item])
  }
  return <details className="ai-v3-workspace-facts ai-v3-workspace-reviews">
    <DisclosureSummary icon="review" label={tV3Panel(lang, 'folderReviews')}
      count={`${items.filter(item => item.status === 'pending' || item.status === 'applying' || item.status === 'restoring').length}/${items.length}`} />
    <div className="ai-v3-disclosure-body">
    {Array.from(byTask, ([runId, group]) => <section key={runId} className="ai-v3-review-group">
      {group[0]?.taskTitle && <strong>{group[0].taskTitle}</strong>}
      {group.map(item => <ReviewItem key={item.id} item={item} lang={lang} onReview={onReview} />)}
    </section>)}
    </div>
  </details>
}
