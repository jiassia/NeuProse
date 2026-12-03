import type { SceneClaim, SceneSourceTable } from '@neuprose/pipelines/slides'
import { canonicalizeSourceTableRowClaim } from './presentation-source-table-claim'
import {
  parsePresentationSourceTables,
  sourceTableClaimMatchesRow,
} from './presentation-source-tables'

type ParsedSourceTable = ReturnType<typeof parsePresentationSourceTables>[number]
type SlidePlacement = {
  id: string
  layoutVariant?: string
  claimIds: readonly string[]
}

export interface CompleteSourceTableBinding {
  claimId: string
  table: SceneSourceTable
  rowIndex: number

  text: string
}

const normalize = (value: string): string => value.replace(/\s+/g, ' ').trim()

export function inferCompleteSourceTableBindings(
  slides: readonly SlidePlacement[],
  claims: readonly SceneClaim[],
  parsedTables: readonly ParsedSourceTable[],
): CompleteSourceTableBinding[] {
  const claimById = new Map(claims.map((claim) => [claim.id, claim]))
  const placements = new Map<string, number>()
  for (const slide of slides)
    for (const claimId of slide.claimIds)
      placements.set(claimId, (placements.get(claimId) ?? 0) + 1)

  const bindings: CompleteSourceTableBinding[] = []
  for (const slide of slides) {
    if (slide.layoutVariant !== 'matrix_feature_table') continue
    const pageClaims = slide.claimIds.flatMap((id) => {
      const claim = claimById.get(id)
      return claim ? [claim] : []
    })
    const index = new Map<string, SceneClaim[]>()
    for (const claim of pageClaims) {
      if (claim.sourceIds.length !== 1) continue
      const key = JSON.stringify([claim.sourceIds[0], normalize(claim.text)])
      const matches = index.get(key) ?? []
      matches.push(claim)
      index.set(key, matches)
    }
    const candidates: CompleteSourceTableBinding[][] = []
    for (const parsed of parsedTables) {
      const table = parsed.table
      if (table.rows.length < 2 || table.rows.length > pageClaims.length) continue

      if (pageClaims.some((claim) => claim.tableRow && claim.tableRow.tableId !== table.id)) continue
      const rows: CompleteSourceTableBinding[] = []
      let valid = true
      for (let rowIndex = 0; rowIndex < table.rows.length; rowIndex++) {
        const raw = parsed.rawRows[rowIndex]
        if (raw === undefined) { valid = false; break }
        const variants = [raw]
        if (parsed.format === 'markdown')
          variants.push(raw.trim().replace(/^\|/, '').replace(/\|$/, '').trim())
        const matching = new Map<string, SceneClaim>()
        for (const value of variants) {
          const key = JSON.stringify([table.sourceId, normalize(value)])
          for (const claim of index.get(key) ?? [])
            if (sourceTableClaimMatchesRow(parsed, rowIndex, claim.text)) matching.set(claim.id, claim)
        }
        if (matching.size !== 1) { valid = false; break }
        const claim = [...matching.values()][0]!
        if (placements.get(claim.id) !== 1 ||
            (claim.tableRow && (claim.tableRow.tableId !== table.id || claim.tableRow.rowIndex !== rowIndex))) {
          valid = false
          break
        }
        const canonical = canonicalizeSourceTableRowClaim(parsed, {
          sourceId: table.sourceId, tableId: table.id, rowIndex, text: claim.text,
        })
        if (!canonical) { valid = false; break }
        rows.push({ claimId: claim.id, table, rowIndex, text: canonical.text })
      }
      if (valid && new Set(rows.map((row) => row.claimId)).size === table.rows.length)
        candidates.push(rows)
    }

    if (candidates.length !== 1) continue
    for (const row of candidates[0]!)
      if (!claimById.get(row.claimId)?.tableRow) bindings.push(row)
  }
  return bindings
}
