export const SHEET_NAV_SCHEME = 'sheetnav://'

export function parseSheetNavHref(href: string): string | null {
  if (!href.startsWith(SHEET_NAV_SCHEME)) return null
  const raw = href.slice(SHEET_NAV_SCHEME.length).trim()
  if (raw === '') return null
  let ref: string
  try {
    ref = decodeURIComponent(raw)
  } catch {

    ref = raw
  }
  return quoteSheetPrefix(ref.trim()) || null
}

function quoteSheetPrefix(ref: string): string {
  const bang = ref.lastIndexOf('!')
  if (bang <= 0) return ref
  const sheet = ref.slice(0, bang)
  const body = ref.slice(bang + 1)
  if (sheet.startsWith("'") || !/[\s'()]/.test(sheet)) return ref
  return `'${sheet.replace(/'/g, "''")}'!${body}`
}
