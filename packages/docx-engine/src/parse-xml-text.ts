import { attrsOf, findChild, type XNode } from './xml-utils'
import { resolveThemeColor } from './theme'
import type { ThemeColors } from './types'

export interface RelInfo {
  target: string
  type: string
  targetMode?: string
}

export function stripHash(v: string): string {
  const t = (v ?? '').trim()
  return t.startsWith('#') ? t.slice(1) : t
}

export function lineTwipsOf(v: string | undefined): number {
  return v !== undefined && /^-?\d+(?:\.\d*)?$/.test(v) ? parseInt(v, 10) : NaN
}

export function colorFrom(
  container: XNode | undefined,
  theme?: ThemeColors | null,
): string | undefined {
  if (!container) return undefined
  const a = attrsOf(findChild(container, 'w:color') ?? {})
  if (a['w:themeColor'] && theme) {
    const resolved = resolveThemeColor(
      a['w:themeColor'],
      theme,
      a['w:themeTint'],
      a['w:themeShade'],
    )
    if (resolved) return resolved
  }
  const val = a['w:val']
  return val && val !== 'auto' ? stripHash(val) : undefined
}

export function autoColorOf(container: XNode | undefined): 'auto' | undefined {
  if (!container) return undefined
  return attrsOf(findChild(container, 'w:color') ?? {})['w:val'] === 'auto' ? 'auto' : undefined
}

export function onOffOf(parent: XNode, name: string): boolean | undefined {
  const child = findChild(parent, name)
  if (!child) return undefined
  const val = attrsOf(child)['w:val']
  if (val === undefined) return true
  return !['0', 'false', 'none', 'off'].includes(val.toLowerCase())
}

export function onOffTagIn(xml: string, name: string): boolean | undefined {

  const tag = new RegExp(`<${name}(?=[\\s/>])[^>]*>`, 'i').exec(xml)?.[0]
  if (tag === undefined) return undefined
  const val = /\bw:val=(?:"([^"]*)"|'([^']*)')/i.exec(tag)
  const raw = val?.[1] ?? val?.[2]
  if (raw === undefined) return true
  return !['0', 'false', 'none', 'off'].includes(raw.toLowerCase())
}

export function plainText(xml: string): string {
  const texts: string[] = []

  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<\/w:tc>/g
  let m: RegExpExecArray | null
  let pendingGap = false
  while ((m = re.exec(xml)) !== null) {
    if (m[0] === '</w:tc>') {
      pendingGap = texts.length > 0
      continue
    }
    if (pendingGap) {
      texts.push(' ')
      pendingGap = false
    }
    texts.push(m[1])
  }
  return decodeEntities(texts.join(''))
}

export function mathTokens(xml: string): string[] {
  const tokens: string[] = []
  const re = /<m:t(?:\s[^>]*)?>([\s\S]*?)<\/m:t>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) tokens.push(decodeEntities(m[1]))
  return tokens
}

export function decodeNumericCharRefs(text: string): string {
  return text.replace(
    /&#(?:x([0-9a-f]+)|([0-9]+));/gi,
    (entity, hex: string | undefined, decimal: string | undefined) => {
      const codePoint = parseInt(hex ?? decimal ?? '', hex ? 16 : 10)
      return Number.isFinite(codePoint) &&
        codePoint >= 0 &&
        codePoint <= 0x10ffff &&
        !(codePoint >= 0xd800 && codePoint <= 0xdfff)
        ? String.fromCodePoint(codePoint)
        : entity
    },
  )
}

export function decodeEntities(text: string): string {
  return decodeNumericCharRefs(text)
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
}

export const EMU_PER_PX = 9525

export const EMU_PER_PT = 12700
