export const OPENABLE_DECK_EXTENSIONS = ['pptx', 'ppt', 'odp', 'otp'] as const

const OPENABLE_DECK_PATTERN = new RegExp(`\\.(${OPENABLE_DECK_EXTENSIONS.join('|')})$`, 'i')

export function isOpenableDeckPath(path: string): boolean {
  return OPENABLE_DECK_PATTERN.test(path.trim())
}

export function deckExtension(path: string): string {
  return path.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1] ?? ''
}
