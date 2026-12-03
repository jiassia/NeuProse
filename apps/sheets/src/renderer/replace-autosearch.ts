import type { IFindReplaceState } from '@univerjs/find-replace'
import { debounceTime, distinctUntilChanged, map, type Observable } from 'rxjs'

export const REPLACE_AUTOSEARCH_DELAY_MS = 300

export interface ReplaceAutoSearchService {
  readonly state$: Observable<IFindReplaceState>
  changeFindString(findString: string): void
  find(): void
}

type SearchOptions = Pick<
  IFindReplaceState,
  'caseSensitive' | 'matchesTheWholeCell' | 'findBy' | 'findScope' | 'findDirection'
>

const OPTION_KEYS: readonly (keyof SearchOptions)[] = [
  'caseSensitive',
  'matchesTheWholeCell',
  'findBy',
  'findScope',
  'findDirection',
]

export type SearchInputs = SearchOptions &
  Pick<IFindReplaceState, 'revealed' | 'replaceRevealed' | 'findString' | 'inputtingFindString'>

const INPUT_KEYS: readonly (keyof SearchInputs)[] = [
  'revealed',
  'replaceRevealed',
  'findString',
  'inputtingFindString',
  ...OPTION_KEYS,
]

export function pickSearchInputs(state: IFindReplaceState): SearchInputs {
  return {
    revealed: state.revealed,
    replaceRevealed: state.replaceRevealed,
    findString: state.findString,
    inputtingFindString: state.inputtingFindString,
    caseSensitive: state.caseSensitive,
    matchesTheWholeCell: state.matchesTheWholeCell,
    findBy: state.findBy,
    findScope: state.findScope,
    findDirection: state.findDirection,
  }
}

export function sameSearchInputs(a: SearchInputs, b: SearchInputs): boolean {
  return INPUT_KEYS.every((key) => a[key] === b[key])
}

export type AutoSearchAction = 'commit-and-search' | 'search' | null

export function planAutoSearch(prev: SearchInputs | null, next: SearchInputs): AutoSearchAction {
  if (!next.revealed || !next.replaceRevealed) return null
  if (next.inputtingFindString.trim() === '') return null
  if (next.inputtingFindString !== next.findString) return 'commit-and-search'
  if (prev && OPTION_KEYS.some((key) => prev[key] !== next[key])) return 'search'
  return null
}

export function installReplaceAutoSearch(
  service: ReplaceAutoSearchService,
  delayMs = REPLACE_AUTOSEARCH_DELAY_MS,
): { dispose(): void } {
  let prev: SearchInputs | null = null

  const sub = service.state$
    .pipe(map(pickSearchInputs), distinctUntilChanged(sameSearchInputs), debounceTime(delayMs))
    .subscribe((inputs) => {
      const action = planAutoSearch(prev, inputs)
      prev = inputs
      if (!action) return
      if (action === 'commit-and-search') service.changeFindString(inputs.inputtingFindString)
      service.find()
    })
  return { dispose: () => sub.unsubscribe() }
}
