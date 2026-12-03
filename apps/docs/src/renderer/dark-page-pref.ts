export const DARK_PAGE_KEY = 'aidocs.darkPage'

export function readDarkPagePref(): boolean | null {
  const raw = globalThis.localStorage?.getItem(DARK_PAGE_KEY)
  if (raw === '1') return true
  if (raw === '0') return false
  return null
}

export function writeDarkPagePref(value: boolean): void {
  globalThis.localStorage?.setItem(DARK_PAGE_KEY, value ? '1' : '0')
}

export function resolveDarkPage(themeDark: boolean): boolean {
  return themeDark ? (readDarkPagePref() ?? true) : false
}
