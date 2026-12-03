import { Mark, Extension } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import type { Selection } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { WikiLinkResolved } from '../../shared/ipc'
import { collectWikiEmbedTargets, embedWidth, isImagePath, wikiEmbedSpans } from './wikiEmbed'
import { resolveImageSrc } from './localImage'

export const WIKI_LINK_RE = /^\[\[([^[\]|\n]+?)(?:\|([^[\]\n]+))?\]\]/

export function wikilinkStart(src: string): number {
  for (let i = 0; i < src.length - 1; i++) {
    if (src[i] !== '[' || src[i + 1] !== '[') continue
    if (i > 0 && src[i - 1] === '\\') continue
    return i
  }
  return -1
}

interface WikiSpan {

  raw: string

  from: number
  to: number
}

function wikiLiterals(text: string): { start: number; end: number; raw: string }[] {
  const out: { start: number; end: number; raw: string }[] = []
  for (let at = 0; at < text.length;) {
    const idx = text.indexOf('[[', at)
    if (idx < 0) break
    const match = WIKI_LINK_RE.exec(text.slice(idx))
    if (!match) {
      at = idx + 2
      continue
    }
    out.push({ start: idx, end: idx + match[0].length, raw: match[0] })
    at = idx + match[0].length
  }
  return out
}

const isWikiText = (node: PmNode | null | undefined): boolean =>
  !!node?.isText && node.marks.some((mark) => mark.type.name === 'wikiLink')

function wikiSpans(doc: PmNode): WikiSpan[] {
  const spans: WikiSpan[] = []
  const walked = new Set<PmNode>()
  doc.descendants((node, pos, parent, index) => {
    if (!parent || !isWikiText(node) || walked.has(node)) return
    const kids: PmNode[] = []
    parent.forEach((child) => kids.push(child))
    let first = index
    while (first > 0 && isWikiText(kids[first - 1])) first--
    let runStart = pos
    for (let i = index; i > first; i--) runStart -= kids[i]!.nodeSize
    let text = ''
    for (let i = first; i < kids.length && isWikiText(kids[i]); i++) {
      walked.add(kids[i]!)
      text += kids[i]!.text ?? ''
    }
    for (const link of wikiLiterals(text)) {

      let cursor = runStart
      for (let i = first; i < kids.length; i++) {
        const end = cursor + kids[i]!.nodeSize
        const from = Math.max(cursor, runStart + link.start)
        const to = Math.min(end, runStart + link.end)
        if (to > from) spans.push({ raw: link.raw, from, to })
        cursor = end
        if (cursor >= runStart + link.end) break
      }
    }
  })
  return spans
}

export function wikiTargetOf(raw: string): string {

  const inner = WIKI_LINK_RE.exec(raw)?.[1] ?? raw.split('|')[0]!
  return inner.trim()
}

export function collectWikiTargets(doc: PmNode): string[] {
  const seen = new Set<string>()
  const out: string[] = []
  for (const span of wikiSpans(doc)) {
    if (seen.has(span.raw)) continue
    seen.add(span.raw)
    out.push(span.raw)
  }
  return out
}

export function wikiFragmentPosition(doc: PmNode, fragment: string): number | null {
  const want = fragment.trim().replace(/\s+/g, ' ').toLowerCase()
  if (!want) return null
  if (want.startsWith('^')) return blockRefPosition(doc, want.slice(1))
  let found: number | null = null
  doc.descendants((node, pos) => {
    if (found !== null || node.type.name !== 'heading') return
    if (node.textContent.replace(/\s+/g, ' ').trim().toLowerCase() === want) found = pos + 1
  })
  return found
}

function blockRefPosition(doc: PmNode, id: string): number | null {
  let found: number | null = null
  const re = new RegExp(`(?:^|\\s)\\^${escapeRegex(id)}\\s*$`, 'i')
  const lone = new RegExp(`^\\s*\\^${escapeRegex(id)}\\s*$`, 'i')
  doc.descendants((node, pos) => {
    if (found !== null) return false
    if (!node.isTextblock || !re.test(node.textContent)) return true
    const $pos = doc.resolve(pos)
    if (lone.test(node.textContent) && $pos.index() > 0) {
      found = pos - $pos.parent.child($pos.index() - 1).nodeSize + 1
    } else {
      found = pos + 1
    }
    return false
  })
  return found
}

function escapeRegex(text: string): string {
  return text.replace(/[.*+?${}()|[\]\\]/g, '\\$&')
}

export interface WikiLinkOptions {

  getDocumentPath(): string

  onOpen(path: string, fragment: string): void

  onUnresolved(target: string, embed: boolean): void

  resolve(fromPath: string, targets: string[]): Promise<Record<string, WikiLinkResolved>>
}

interface WikiState {
  decorations: DecorationSet
  answers: Record<string, WikiLinkResolved>
}

const EMPTY: WikiState = { decorations: DecorationSet.empty, answers: {} }

const key = new PluginKey<WikiState>('wikiLinkResolve')

function markedText(node: any): string {
  return node.textContent ?? node.content?.[0]?.text ?? ''
}

export const WikiLinkResolve = Extension.create<WikiLinkOptions>({
  name: 'wikiLinkResolve',

  addOptions() {
    return {
      getDocumentPath: () => '',
      onOpen: () => {},
      onUnresolved: () => {},
      resolve: (fromPath, targets) => window.markdownApi.resolveWikiLinks({ fromPath, targets }),
    }
  },

  addProseMirrorPlugins() {
    const options = this.options
    let timer: ReturnType<typeof setTimeout> | undefined
    let generation = 0

    let asked = ''

    const blockedPictures = new Set<string>()

    const resolveNow = async (view: EditorView, repaint = false) => {

      const raws = [
        ...collectWikiTargets(view.state.doc),
        ...collectWikiEmbedTargets(view.state.doc),
      ]
      if (raws.length === 0) {
        asked = ''
        if (view.isDestroyed) return
        view.dispatch(view.state.tr.setMeta(key, { decorations: DecorationSet.empty, answers: {} }))
        return
      }
      const fromPath = options.getDocumentPath()
      const question = `${fromPath}\u0000${raws.join('\u0000')}`

      if (!repaint && question === asked) return
      const mine = ++generation

      const targets = [...new Set(raws.map(wikiTargetOf))]
      let resolved: Record<string, WikiLinkResolved>
      try {
        resolved = await options.resolve(fromPath, targets)
      } catch {
        return
      }

      if (mine !== generation || view.isDestroyed) return
      asked = question
      const answers: Record<string, WikiLinkResolved> = {}
      for (const raw of raws) {
        const answer = resolved[wikiTargetOf(raw)]
        if (answer) answers[raw] = answer
      }

      const linkDecorations = wikiSpans(view.state.doc).map((span) =>
        Decoration.inline(span.from, span.to, {
          class: answers[span.raw]?.found ? 'wiki-link-resolved' : 'wiki-link-unresolved',
          'data-wiki-target': span.raw,
        }),
      )

      const blocked = blockedPictures
      const embedDecorations: Decoration[] = []
      for (const span of wikiEmbedSpans(view.state.doc)) {
        const answer = answers[span.inner]
        const found = answer?.found === true

        const picture = found && isImagePath(answer!.path) && !blocked.has(span.inner)
        embedDecorations.push(
          Decoration.node(span.from, span.to, {
            class: `${found ? 'wiki-embed-resolved' : 'wiki-embed-unresolved'}${
              picture ? ' wiki-embed-image' : ''
            }`,
            'data-wiki-target': span.inner,
            'data-wiki-embed': '1',
          }),
        )
        if (picture) {
          const width = embedWidth(`![[${span.inner}]]`)
          const target = span.inner
          embedDecorations.push(
            Decoration.widget(
              span.to,
              () => {
                const img = document.createElement('img')
                img.className = 'wiki-embed-img'
                img.src = resolveImageSrc(answer!.path)
                img.alt = span.inner
                if (width !== null) img.style.width = `${width}px`

                img.addEventListener('error', () => {
                  if (blockedPictures.has(target)) return
                  blockedPictures.add(target)
                  void resolveNow(view, true)
                })
                return img
              },
              { side: 10 },
            ),
          )
        }
      }
      view.dispatch(
        view.state.tr.setMeta(key, {
          decorations: DecorationSet.create(view.state.doc, [
            ...linkDecorations,
            ...embedDecorations,
          ]),
          answers,
        }),
      )
    }

    const schedule = (view: EditorView) => {
      if (timer) clearTimeout(timer)

      timer = setTimeout(() => void resolveNow(view), 150)
    }

    return [
      new Plugin<WikiState>({
        key,
        state: {
          init: () => EMPTY,
          apply: (tr, old) =>
            tr.getMeta(key) ?? { ...old, decorations: old.decorations.map(tr.mapping, tr.doc) },
        },
        props: {
          decorations: (state) => (key.getState(state) ?? EMPTY).decorations,
          handleClick: (view, _pos, event) => {
            const el = (event.target as HTMLElement | null)?.closest<HTMLElement>(
              '[data-wiki-target]',
            )
            if (!el) return false

            const embed = el.getAttribute('data-wiki-embed') === '1'
            if (!embed && !event.metaKey && !event.ctrlKey) return false
            const raw = el.getAttribute('data-wiki-target') ?? ''
            const answer = (key.getState(view.state) ?? EMPTY).answers[raw]
            if (answer?.found) options.onOpen(answer.path, answer.fragment)
            else options.onUnresolved(raw, embed)
            return true
          },
        },
        view: (view) => {
          schedule(view)
          return {
            update: (v, prevState) => {
              if (v.state.doc !== prevState.doc) schedule(v)
            },
            destroy: () => {
              if (timer) clearTimeout(timer)
            },
          }
        },
      }),
    ]
  },
})

export const WikiLink = Mark.create({
  name: 'wikiLink',

  priority: 1100,

  markdownTokenizer: {
    name: 'wikiLink',
    level: 'inline',
    start: wikilinkStart,
    tokenize: (src: string) => {
      const match = WIKI_LINK_RE.exec(src)
      if (!match) return undefined

      return { type: 'wikiLink', raw: match[0] }
    },
  },

  parseMarkdown: (token: Record<string, unknown>, helpers: any) =>
    helpers.applyMark('wikiLink', helpers.parseInline([{ type: 'text', text: String(token.raw) }])),

  renderMarkdown: (node: any) => markedText(node),

  renderHTML() {

    return ['a', { class: 'wiki-link' }, 0]
  },
})

interface WikiAliasState {

  links: HiddenLink[]
  decorations: DecorationSet
}

interface HiddenLink {
  from: number
  to: number
  hidden: [number, number][]
}

const aliasEmpty: WikiAliasState = { links: [], decorations: DecorationSet.empty }

export const wikiAliasDisplayKey = new PluginKey<WikiAliasState>('wikiAliasDisplay')

function hiddenLinks(doc: PmNode): HiddenLink[] {
  const out: HiddenLink[] = []
  for (const span of wikiSpans(doc)) {

    if (span.to - span.from !== span.raw.length) continue
    const pipe = span.raw.indexOf('|')
    if (pipe < 0) continue

    out.push({
      from: span.from,
      to: span.to,
      hidden: [
        [span.from, span.from + pipe + 1],
        [span.to - 2, span.to],
      ],
    })
  }
  return out
}

function aliasDecorations(doc: PmNode, links: HiddenLink[], sel: Selection): DecorationSet {
  const out: Decoration[] = []
  for (const link of links) {
    if (sel.from <= link.to && sel.to >= link.from) continue
    for (const [from, to] of link.hidden)
      out.push(Decoration.inline(from, to, { class: 'wiki-alias-hidden' }))
  }
  return DecorationSet.create(doc, out)
}

export const WikiAliasDisplay = Extension.create({
  name: 'wikiAliasDisplay',

  addProseMirrorPlugins() {
    return [
      new Plugin<WikiAliasState>({
        key: wikiAliasDisplayKey,
        state: {
          init: (_config, state) => {
            const links = hiddenLinks(state.doc)
            return { links, decorations: aliasDecorations(state.doc, links, state.selection) }
          },
          apply: (tr, old) => {
            if (!tr.docChanged && !tr.selectionSet) return old
            const links = tr.docChanged ? hiddenLinks(tr.doc) : old.links
            return { links, decorations: aliasDecorations(tr.doc, links, tr.selection) }
          },
        },
        props: {
          decorations: (state) => (wikiAliasDisplayKey.getState(state) ?? aliasEmpty).decorations,
        },
      }),
    ]
  },
})
