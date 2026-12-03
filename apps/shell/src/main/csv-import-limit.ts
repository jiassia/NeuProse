import { CSV_IMPORT_DEFAULT_LIMIT_MB, CSV_IMPORT_LIMIT_CHOICES_MB } from '../shared/home-api'

export function csvImportLimitMb(settings: Record<string, unknown>): number {
  const saved = settings.csvImportLimitMb
  const mb = typeof saved === 'number' ? saved : CSV_IMPORT_DEFAULT_LIMIT_MB
  return CSV_IMPORT_LIMIT_CHOICES_MB.includes(mb as (typeof CSV_IMPORT_LIMIT_CHOICES_MB)[number])
    ? mb
    : CSV_IMPORT_DEFAULT_LIMIT_MB
}
