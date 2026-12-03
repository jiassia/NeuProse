import type { Block, TableModel } from '@neuprose/docx-engine'

export const CHARS_PER_BLOCK = 110
export const LARGE_DOC_READ_ONLY_WEIGHT = 115_000
export const HUGE_DOC_REFUSE_WEIGHT = 230_000

export const LITE_DOC_WEIGHT = 4_000

export type OpenTier = 'normal' | 'lite' | 'readOnly' | 'refuse'

export function openTierFor(weight: number): OpenTier {
  if (weight > HUGE_DOC_REFUSE_WEIGHT) return 'refuse'
  if (weight > LARGE_DOC_READ_ONLY_WEIGHT) return 'readOnly'
  if (weight > LITE_DOC_WEIGHT) return 'lite'
  return 'normal'
}

export function docWeight(blocks: Block[]): number {
  return blocks.length + Math.round(docTextLength(blocks) / CHARS_PER_BLOCK)
}

export function docTextLength(blocks: Block[]): number {
  let n = 0
  for (const b of blocks) {
    if (b.runs) for (const r of b.runs) n += r.text.length
    if (b.table) n += tableTextLength(b.table)
  }
  return n
}

function tableTextLength(table: TableModel): number {
  let n = 0
  for (const row of table.rows) {
    for (const cell of row) {
      for (const p of cell.paras) n += p.length
      for (const nested of cell.nestedTables ?? []) n += tableTextLength(nested)
    }
  }
  return n
}
