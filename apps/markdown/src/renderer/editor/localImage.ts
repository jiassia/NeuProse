import type { JSONContent } from '@tiptap/core'
import { Image } from '@tiptap/extension-image'
import { Link } from '@tiptap/extension-link'
import { Paragraph } from '@tiptap/extension-paragraph'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { MAX_PASTED_IMAGE_BYTES } from '../../shared/ipc'
import { t } from '../i18n/locale'
import { showToast } from '../components/toast-bus'
import { getImageHostConfig } from '../imageHostCache'

let imageBaseDir: string | null = null

export function setImageBaseDir(dir: string | null): void {
  imageBaseDir = dir
}

export function dirOf(path: string): string {
  const i = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'))
  if (i > 0) return path.slice(0, i)
  if (i === 0) return path.slice(0, 1)
  return path
}

export const VIEW_IMAGE_EVENT = 'markdown-view-image'

export function resolveImageSrc(src: string, baseDir: string | null = imageBaseDir): string {
  if (!src) return src

  const encodeSegment = (seg: string) => encodeURIComponent(seg).replace(/%3A/gi, ':')
  const toAssetUrl = (path: string) =>
    `md-asset://${path.startsWith('/') ? '' : '/'}${path.replace(/\\/g, '/').split('/').map(encodeSegment).join('/')}`

  if (src.startsWith('/') || /^[a-zA-Z]:[\\/]/.test(src)) return toAssetUrl(decodePath(src))
  if (/^[a-z][a-z0-9+.-]*:/i.test(src)) return src
  if (!baseDir) return src
  return toAssetUrl(`${baseDir.replace(/\\/g, '/').replace(/\/$/, '')}/${decodePath(src)}`)
}

function decodePath(path: string): string {
  try {
    return decodeURIComponent(path)
  } catch {
    return path
  }
}

export function unresolveImageSrc(src: string, baseDir: string | null = imageBaseDir): string {
  if (!src.startsWith('md-asset://')) return src

  let path = decodePath(src.slice('md-asset://'.length))

  if (/^\/[a-zA-Z]:\//.test(path)) path = path.slice(1)
  if (baseDir) {
    const base = `${baseDir.replace(/\\/g, '/').replace(/\/$/, '')}/`
    if (path.startsWith(base)) return path.slice(base.length)
  }
  return path
}

const EXT_BY_MIME: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
}

function imageFileIn(data: DataTransfer | null): File | null {
  for (const file of data?.files ?? []) {
    if (EXT_BY_MIME[file.type]) return file
  }
  return null
}

async function persistAndInsert(
  editor: import('@tiptap/core').Editor,
  file: File,
  pos: number,
): Promise<void> {
  if (file.size > MAX_PASTED_IMAGE_BYTES) {
    showToast(t('imageTooLarge', { mb: Math.round(MAX_PASTED_IMAGE_BYTES / 1024 / 1024) }), 'error')
    return
  }
  const bytes = new Uint8Array(await file.arrayBuffer())
  let binary = ''
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  }
  const base64 = btoa(binary)
  const alt = file.name.replace(/\.[a-z0-9]+$/i, '')

  const host = await getImageHostConfig()
  if (host) {
    const up = await window.markdownApi.uploadImage({
      base64,
      ext: EXT_BY_MIME[file.type]!,
      name: file.name,
    })
    if (up.ok && up.url) {
      editor
        .chain()
        .focus()
        .insertContentAt(pos, { type: 'image', attrs: { src: up.url, alt } })
        .run()
      return
    }
    showToast(t('imageHostFallback', { error: up.error ?? '' }), 'error')
  }
  const rel = await window.markdownApi.saveImage({ base64, ext: EXT_BY_MIME[file.type]! })

  if (!rel) {
    showToast(t('imageNeedsSavedDocument'), 'error')
    return
  }
  editor
    .chain()
    .focus()
    .insertContentAt(pos, { type: 'image', attrs: { src: rel, alt } })
    .run()
}

const attr = (value: unknown) =>
  String(value)
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')

function imageMarkdown(attrs: JSONContent['attrs']): string {
  const src = String(attrs?.src ?? '')
  const alt = String(attrs?.alt ?? '')
  const title = String(attrs?.title ?? '')
  const escapedAlt = alt.replace(/[\\[\]]/g, '\\$&')
  const destination = /[\s()<>\\"]/u.test(src) ? `<${src.replace(/[\\<>]/g, '\\$&')}>` : src
  const titleText = title ? ` ${JSON.stringify(title)}` : ''

  if (attrs?.width != null || attrs?.height != null) {
    const parts = [`src="${attr(src)}"`]
    if (alt) parts.push(`alt="${attr(alt)}"`)
    if (title) parts.push(`title="${attr(title)}"`)
    if (attrs.width != null) parts.push(`width="${attr(attrs.width)}"`)
    if (attrs.height != null) parts.push(`height="${attr(attrs.height)}"`)
    return `<img ${parts.join(' ')} />`
  }
  return `![${escapedAlt}](${destination}${titleText})`
}

export const LocalImage = Image.extend({
  addOptions() {
    return { ...this.parent!(), inline: true }
  },

  addAttributes() {
    return {
      ...this.parent?.(),

      src: {
        default: null,
        parseHTML: (element) => unresolveImageSrc(element.getAttribute('src') ?? ''),
        renderHTML: (attrs) => ({ src: resolveImageSrc(String(attrs.src ?? '')) }),
      },
    }
  },

  renderMarkdown: (node) => {
    const image = imageMarkdown(node.attrs)
    const link = node.marks?.find((mark) => mark.type === 'link')
    if (!link) return image
    const href = String(link.attrs?.href ?? '')
    const title = String(link.attrs?.title ?? '')
    return title ? `[${image}](${href} "${title}")` : `[${image}](${href})`
  },

  addProseMirrorPlugins() {
    const editor = this.editor
    return [
      new Plugin({
        key: new PluginKey('localImageUpload'),
        props: {
          handleDoubleClickOn(_view, _pos, node, _nodePos, event) {
            if (node.type.name !== 'image') return false
            const src = (event.target as HTMLImageElement | null)?.currentSrc
            if (!src) return false
            window.dispatchEvent(new CustomEvent(VIEW_IMAGE_EVENT, { detail: { src } }))
            return true
          },
          handlePaste(view, event) {
            const file = imageFileIn(event.clipboardData)
            if (!file) return false
            void persistAndInsert(editor, file, view.state.selection.from)
            return true
          },
          handleDrop(view, event, _slice, moved) {
            if (moved) return false
            const file = imageFileIn(event.dataTransfer)
            if (!file) return false
            const pos =
              view.posAtCoords({ left: event.clientX, top: event.clientY })?.pos ??
              view.state.selection.from
            void persistAndInsert(editor, file, pos)
            return true
          },
        },
      }),
    ]
  },
})

function markImages(
  content: JSONContent[],
  mark: { type: string; attrs: JSONContent['attrs'] },
): JSONContent[] {
  return content.map((node) => {
    if (node.type === 'image') return { ...node, marks: [...(node.marks ?? []), mark] }
    if (node.content) return { ...node, content: markImages(node.content, mark) }
    return node
  })
}

export const ImageAwareLink = Link.extend({
  parseMarkdown: (token, helpers) => {
    const attrs = { href: token.href, title: token.title || null }
    const content = markImages(helpers.parseInline(token.tokens || []), { type: 'link', attrs })
    return helpers.applyMark('link', content, attrs)
  },
})

export const ImageParagraph = Paragraph.extend({
  parseMarkdown: (token, helpers) => {
    const parsed = Paragraph.config.parseMarkdown!(token, helpers)
    return Array.isArray(parsed) ? helpers.createNode('paragraph', undefined, parsed) : parsed
  },
})
