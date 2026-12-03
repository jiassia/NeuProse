export const SPELLCHECK_KEY = 'aidocs.spellcheck'

export function spellcheckEnabled(): boolean {
  return localStorage.getItem(SPELLCHECK_KEY) !== '0'
}
