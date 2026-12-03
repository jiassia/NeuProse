export const SHELL_BACKGROUND_LIGHT = '#ffffff'
export const SHELL_BACKGROUND_DARK = '#232326'

export function shellWindowBackground(dark: boolean): string {
  return dark ? SHELL_BACKGROUND_DARK : SHELL_BACKGROUND_LIGHT
}
