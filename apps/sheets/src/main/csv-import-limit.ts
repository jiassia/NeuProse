import { CSV_IMPORT_DEFAULT_LIMIT_MB } from '@neuprose/xlsx-gateway/gateway/csv-limits'

let limitBytes = CSV_IMPORT_DEFAULT_LIMIT_MB * 1024 * 1024

export function delimitedImportLimit(): number {
  return limitBytes
}

export function setDelimitedImportLimit(bytes: number): void {
  if (!Number.isInteger(bytes) || bytes <= 0) return
  limitBytes = bytes
}
