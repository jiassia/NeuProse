export function armColorInput(input: HTMLInputElement): void {
  const m = /^#([0-9a-fA-F]{6})$/.exec(input.value)
  if (!m) return
  const rgb = parseInt(m[1]!, 16) ^ 1
  input.value = `#${rgb.toString(16).padStart(6, '0')}`
}

export function toPickerHex(color: string | undefined): string | null {
  if (!color) return null
  const m = /^#?([0-9a-fA-F]{6})/.exec(color)
  return m ? `#${m[1]!.toLowerCase()}` : null
}
