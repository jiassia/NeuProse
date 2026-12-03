export const SPELLCHECK_KEY = 'aisheets.spellcheck'
export const SPELL_DICTIONARY_KEY = 'aisheets.spell-dictionary'

export type StringStorage = Pick<Storage, 'getItem' | 'setItem'>

export function spellcheckEnabled(storage: StringStorage = globalThis.localStorage): boolean {
  return storage.getItem(SPELLCHECK_KEY) !== '0'
}

export function storeSpellcheckEnabled(
  enabled: boolean,
  storage: StringStorage = globalThis.localStorage,
): void {
  storage.setItem(SPELLCHECK_KEY, enabled ? '1' : '0')
}

const DICTIONARY_CAP = 500

export function loadLearnedWords(storage: StringStorage = globalThis.localStorage): string[] {
  try {
    const raw = storage.getItem(SPELL_DICTIONARY_KEY)
    if (!raw) return []
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return []
    return parsed.filter((word): word is string => typeof word === 'string' && word.length > 0)
  } catch {
    return []
  }
}

export function saveLearnedWords(
  words: readonly string[],
  storage: StringStorage = globalThis.localStorage,
): void {

  const trimmed = [...new Set(words)].slice(-DICTIONARY_CAP)
  try {
    storage.setItem(SPELL_DICTIONARY_KEY, JSON.stringify(trimmed))
  } catch {

  }
}
