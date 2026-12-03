import type { ExternalLinkCell } from '../shared/desktop-api'
import type { PinnedClosureCell } from './univer-state'

export function externalLinkOverlayCell(cell: ExternalLinkCell): PinnedClosureCell | null {
  switch (cell.kind) {
    case 'number': {
      const numeric = cell.number ?? Number(cell.formatted)

      return Number.isFinite(numeric) ? { v: numeric } : null
    }
    case 'boolean':
      return { v: /^(?:true|1)$/i.test(cell.formatted) }
    case 'error':
      return { v: cell.formatted, isError: true }
    case 'text':
      return { v: cell.formatted }
    default:
      return null
  }
}
