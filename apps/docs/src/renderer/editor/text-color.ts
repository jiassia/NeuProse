import { dkColor } from './dark-page'

const AUTO_INK_CSS = 'var(--docs-paper-ink)'

export function textColorValue(color: string): string {
  return color === 'auto' ? AUTO_INK_CSS : `#${color}`
}

export function textColorDecls(color: string): string[] {
  return color === 'auto' ? [`color:${AUTO_INK_CSS}`] : [`color:#${color}`, dkColor(color)]
}
