import { ProviderLogo as SharedProviderLogo } from '@neuprose/ui'

const SEARCH_MARKS: Record<string, string> = {
  serper: 'SE',
  serply: 'SY',
  searchapi: 'SA',
  tavily: 'T',
  parallel: 'P',
  exa: 'E',
  firecrawl: 'F',
  keenable: 'K',
}

export function ProviderLogo({ id }: { id: string }) {
  if (SEARCH_MARKS[id]) {
    return (
      <span className="set-provider-logo set-search-provider-mark" aria-hidden="true">
        {SEARCH_MARKS[id]}
      </span>
    )
  }
  return <SharedProviderLogo id={id} className="set-provider-logo" />
}
