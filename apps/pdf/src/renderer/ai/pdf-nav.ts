export const PDF_NAV_SCHEME = 'pdfnav://'

export function parsePdfNavHref(href: string): number | null {
  const m = /^pdfnav:\/\/page\/(\d+)$/.exec(href)
  return m ? Number(m[1]) : null
}
