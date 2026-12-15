import type { CommentInfo } from '@neuprose/docx-engine'
import { REVISION_INK_COUNT } from './revision-filters'

export const inkVar = (idx: number) =>
  idx === 0 ? 'var(--docs-paper-rev-ink)' : `var(--docs-paper-rev-ink-${idx})`

export function authorInk(name: string): string {
  let h = 0
  for (let i = 0; i < name.length; i++) h = (h * 31 + name.charCodeAt(i)) >>> 0
  return inkVar(h % REVISION_INK_COUNT)
}

export function authorInitials(c: Pick<CommentInfo, 'author' | 'initials'>): string {
  const initials = c.initials?.trim()
  const words = (c.author ?? '').trim().split(/\s+/).filter(Boolean)
  const first = initials || words[0]
  if (!first) return '?'
  // Word sometimes stores a full display name as initials. Use a single
  // full-width glyph, or up to two Latin initials in the same space.
  const chars = Array.from(first)
  if (/[^\p{Script=Latin}\p{Number}]/u.test(chars[0])) return chars[0]
  const second = !initials && words.length > 1 ? Array.from(words.at(-1)!)[0] : chars[1]
  return (chars[0] + (second ?? '')).trim().toUpperCase()
}

export function absoluteDate(iso?: string | null): string {
  if (!iso) return ''
  const d = new Date(iso)
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleString()
}
