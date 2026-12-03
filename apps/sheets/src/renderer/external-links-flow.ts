import type {
  ExternalLinkOps,
  ExternalLinkUsageCell,
  ExternalLinkUsageResult,
  ExternalLinksUpdateResult,
} from '../shared/desktop-api'

export interface ExternalLinksUpdateDeps {

  readonly save: () => Promise<{ readonly ok: boolean; readonly reason?: string }>

  readonly update: () => Promise<ExternalLinksUpdateResult>

  readonly apply: (report: ExternalLinksUpdateResult) => void

  readonly onStatuses: (report: ExternalLinksUpdateResult) => void
}

export async function updateExternalLinksFlow(deps: ExternalLinksUpdateDeps): Promise<boolean> {
  const saved = await deps.save()
  if (!saved.ok && saved.reason !== 'no-edits') return false
  const report = await deps.update()
  deps.apply(report)
  deps.onStatuses(report)
  await deps.save()
  return true
}

export interface ExternalLinkBreakDeps {

  readonly index: number

  readonly readUsage: () => Promise<ExternalLinkUsageResult>

  readonly journal: (cells: readonly ExternalLinkUsageCell[]) => Promise<() => Promise<void>>

  readonly queue: (ops: ExternalLinkOps) => void
  readonly clear: () => void
  readonly save: () => Promise<{ readonly ok: boolean; readonly reason?: string }>
}

export async function breakExternalLinkFlow(deps: ExternalLinkBreakDeps): Promise<boolean> {
  const usage = await deps.readUsage()
  const entry = usage.links.find((link) => link.index === deps.index)
  const restore = entry === undefined ? null : await deps.journal(entry.cells)
  deps.queue({ broken: [deps.index], retargets: [] })
  try {
    const outcome = await deps.save()
    if (!outcome.ok && restore !== null) await restore()
    return outcome.ok
  } finally {
    deps.clear()
  }
}
