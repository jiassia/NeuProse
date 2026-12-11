import type { Lang, Params } from '@neuprose/i18n'
import type { RecentPage } from '../../shared/home-api'
import type { StringKey } from './locale'

export function visiblePageCount(page: Pick<RecentPage, 'total'>): number {
  return page.total
}

const rulesCache = new Map<Lang, Intl.PluralRules>()

export function fileCountLabel(
  count: number,
  lang: Lang,
  t: (key: StringKey, params?: Params) => string,
): string {
  let rules = rulesCache.get(lang)
  if (!rules) {
    rules = new Intl.PluralRules(lang)
    rulesCache.set(lang, rules)
  }
  const category = rules.select(count)
  return t(category === 'one' ? 'fileCountOne' : 'fileCount', { n: count })
}
