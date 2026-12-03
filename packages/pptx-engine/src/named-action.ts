const SHOWJUMP_ACTION = 'ppaction://hlinkshowjump?jump='

export const NAMED_ACTIONS = [
  'nextslide',
  'previousslide',
  'firstslide',
  'lastslide',
  'lastslideviewed',
  'endshow',
] as const
export type NamedAction = (typeof NAMED_ACTIONS)[number]

export function namedActionOf(action: string | undefined | null): NamedAction | null {
  if (!action || !action.startsWith(SHOWJUMP_ACTION)) return null
  const name = action.slice(SHOWJUMP_ACTION.length)
  return (NAMED_ACTIONS as readonly string[]).includes(name) ? (name as NamedAction) : null
}

export function namedActionAttr(action: string): string {
  return SHOWJUMP_ACTION + action
}
