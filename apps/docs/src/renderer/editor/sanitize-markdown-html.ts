import { safeExternalUrl } from '@neuprose/electron-utils/safe-external-url'
import { PERSISTABLE_IMAGE_URL } from './persistable-image'

const LINK_PROTOCOLS = ['http:', 'https:', 'mailto:'] as const

const DROPPED_TAGS = [
  'applet',
  'base',
  'embed',
  'form',
  'frame',
  'frameset',
  'iframe',
  'link',
  'math',
  'meta',
  'noscript',
  'object',
  'script',
  'style',
  'svg',
  'template',
]

const URL_ATTRIBUTES = new Set([
  'action',
  'background',
  'cite',
  'data',
  'formaction',
  'href',
  'longdesc',
  'ping',
  'poster',
  'src',
  'xlink:href',
])

const DROPPED_ATTRIBUTES = new Set(['srcdoc'])

const isFragment = (value: string): boolean => value.startsWith('#')

function cleanAttributes(el: Element): void {
  for (const { name, value } of Array.from(el.attributes)) {
    const attr = name.toLowerCase()

    if (DROPPED_ATTRIBUTES.has(attr) || attr.startsWith('on')) {
      el.removeAttribute(name)
      continue
    }
    if (!URL_ATTRIBUTES.has(attr)) continue
    const url = value.trim()
    if (isFragment(url) || safeExternalUrl(url, { allowedProtocols: LINK_PROTOCOLS })) continue

    if (attr === 'src' && el.tagName === 'IMG' && PERSISTABLE_IMAGE_URL.test(url)) continue
    el.removeAttribute(name)
  }
  for (const child of Array.from(el.children)) cleanAttributes(child)
}

export function sanitizeMarkdownHtml(html: string): string {
  const body = new DOMParser().parseFromString(html, 'text/html').body
  for (const el of Array.from(body.querySelectorAll(DROPPED_TAGS.join(',')))) el.remove()
  for (const el of Array.from(body.querySelectorAll('*'))) cleanAttributes(el)
  return body.innerHTML
}
