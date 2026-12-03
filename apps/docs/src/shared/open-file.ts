export const OPENABLE_DOC_EXTENSIONS = ['docx', 'odt', 'ott', 'doc', 'dot', 'hwpx', 'hwp'] as const

const OPENABLE_DOC_PATTERN = new RegExp(`\\.(${OPENABLE_DOC_EXTENSIONS.join('|')})$`, 'i')

export function isOpenableDocPath(path: string): boolean {
  return OPENABLE_DOC_PATTERN.test(path.trim())
}

export type DocImportKind = 'odf' | 'word97' | 'hwp'

export function docImportKindForPath(path: string): DocImportKind | null {
  const extension = path
    .trim()
    .toLowerCase()
    .match(/\.([a-z0-9]+)$/)?.[1]
  if (extension === 'odt' || extension === 'ott') return 'odf'
  if (extension === 'doc' || extension === 'dot') return 'word97'
  if (extension === 'hwp' || extension === 'hwpx') return 'hwp'
  return null
}

export function findOpenableDocPath(argv: readonly string[]): string | null {
  return (
    argv.find((arg) => {
      const value = arg.trim()
      return value.length > 0 && !value.startsWith('-') && isOpenableDocPath(value)
    }) ?? null
  )
}
