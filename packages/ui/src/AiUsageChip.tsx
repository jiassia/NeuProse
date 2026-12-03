import React from 'react'
import type { Lang } from '@neuprose/i18n'
import type { AgentTokenUsage } from '@neuprose/agent-core'
import { AI_USAGE_LABELS } from './strings-ai-usage'
import './ai-usage.css'

export type AiTokenUsageView = AgentTokenUsage

export function formatTokenCount(n: number): string {
  if (n >= 1_000_000) return `${(n / 1_000_000).toFixed(1).replace(/\.0$/, '')}M`
  if (n >= 1_000) return `${(n / 1_000).toFixed(1).replace(/\.0$/, '')}k`
  return String(n)
}

export function addTokenUsage(
  prev: AgentTokenUsage | undefined,
  delta: AgentTokenUsage,
): AgentTokenUsage {
  const out: AgentTokenUsage = { ...(prev ?? {}) }
  if (delta.inputTokens !== undefined) out.inputTokens = (out.inputTokens ?? 0) + delta.inputTokens
  if (delta.outputTokens !== undefined)
    out.outputTokens = (out.outputTokens ?? 0) + delta.outputTokens
  return out
}

function usageText(usage: AgentTokenUsage): string {
  const parts: string[] = []
  if (usage.inputTokens !== undefined) parts.push(`↑${formatTokenCount(usage.inputTokens)}`)
  if (usage.outputTokens !== undefined) parts.push(`↓${formatTokenCount(usage.outputTokens)}`)
  return parts.join(' ')
}

export function AiUsageChip({
  usage,
  session,
  lang,
}: {
  readonly usage: AgentTokenUsage

  readonly session?: boolean | undefined
  readonly lang: Lang
}): React.JSX.Element | null {
  const text = usageText(usage)
  if (!text) return null
  const title = session ? AI_USAGE_LABELS[lang].sessionTitle : AI_USAGE_LABELS[lang].runTitle
  return (
    <span className="ai-usage-chip" title={title}>
      {session ? 'Σ ' : ''}
      {text}
    </span>
  )
}
