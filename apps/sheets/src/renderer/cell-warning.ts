export function isNumericIdentifierText(value: string): boolean {
  return /^\d{7,}$/.test(value.trim())
}
