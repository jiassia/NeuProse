import { Extension } from '@tiptap/core'
import { PluginKey } from '@tiptap/pm/state'
import { Suggestion } from '@tiptap/suggestion'
import type { SuggestionProps } from '@tiptap/suggestion'
import type { Editor, Range } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { WikiCreateNoteResult, WikiHeadEntry, WikiNoteEntry } from '../../shared/ipc'

function queryNamePart(query: string): string {
  const cut = Math.min(
    ...[query.indexOf('|'), query.indexOf('#')].map((at) => (at < 0 ? query.length : at)),
  )
  return query.slice(0, cut)
}

function queryFragmentPart(query: string): string {
  const at = query.indexOf('#')
  if (at < 0) return ''
  const rest = query.slice(at + 1)
  const bar = rest.indexOf('|')
  return bar < 0 ? rest : rest.slice(0, bar)
}

export type WikiSuggestItem =
  | { kind: 'note'; entry: WikiNoteEntry }
  | { kind: 'heading'; text: string; level: number }
  | { kind: 'block'; id: string; text: string }

function createNameOf(props: SuggestionProps<WikiSuggestItem>): string {
  return queryNamePart(props.query).trim()
}

const TRAILING_ID_RE = /(?:^|\s)\^([A-Za-z0-9-]+)\s*$/

const addressableHeading = (text: string): boolean => !/[[\]|]/.test(text)

export function docFragmentItems(doc: PmNode, fragmentQuery: string): WikiSuggestItem[] {
  const q = fragmentQuery.replace(/^\^/, '').trim().toLowerCase()
  const wantBlocks = fragmentQuery.startsWith('^')
  const out: WikiSuggestItem[] = []
  doc.descendants((node) => {
    if (node.type.name === 'heading' && !wantBlocks) {

      const text = node.textContent
        .replace(/\s+/g, ' ')
        .replace(/\s*\^[A-Za-z0-9-]+\s*$/, '')
        .trim()
      if (text && addressableHeading(text) && (!q || text.toLowerCase().includes(q))) {
        out.push({ kind: 'heading', text, level: Number(node.attrs.level ?? 1) })
      }
    }

    if (wantBlocks && node.isTextblock && node.type.name !== 'codeBlock') {
      const match = TRAILING_ID_RE.exec(node.textContent)
      if (match) {
        const id = match[1]!
        const text = node.textContent.slice(0, match.index).trim()
        if (!q || id.toLowerCase().includes(q) || text.toLowerCase().includes(q)) {
          out.push({ kind: 'block', id, text })
        }
      }
    }
    return true
  })
  return out.slice(0, 50)
}

const headsCache = new Map<string, Promise<WikiHeadEntry[]>>()

function fetchWikiHeads(getPath: () => string, name: string): Promise<WikiHeadEntry[]> {
  const key = `${getPath()}\u0000${name}`
  const cached = headsCache.get(key)
  if (cached) return cached
  let pending: Promise<WikiHeadEntry[]>

  if (typeof window.markdownApi?.wikiHeads !== 'function') {
    pending = Promise.resolve([])
  } else {
    pending = window.markdownApi
      .wikiHeads({ target: name, fromPath: getPath() })
      .catch(() => [] as WikiHeadEntry[])
  }
  headsCache.set(key, pending)
  return pending
}

export function invalidateWikiHeads(): void {
  headsCache.clear()
}

export function filterWikiHeads(
  entries: WikiHeadEntry[],
  fragmentQuery: string,
): WikiSuggestItem[] {
  const q = fragmentQuery.replace(/^\^/, '').trim().toLowerCase()
  const wantBlocks = fragmentQuery.startsWith('^')
  return entries
    .filter((entry) => (entry.kind === 'heading' ? !wantBlocks : wantBlocks))
    .filter((entry) => entry.kind !== 'heading' || addressableHeading(entry.text))
    .filter((entry) => {
      if (!q) return true
      return entry.kind === 'heading'
        ? entry.text.toLowerCase().includes(q)
        : entry.id.toLowerCase().includes(q) || entry.text.toLowerCase().includes(q)
    })
    .slice(0, 50)
}

function embedPrefixBefore(editor: Editor, range: Range): string {
  return editor.state.doc.textBetween(Math.max(0, range.from - 1), range.from, undefined, '\ufffc')
}

async function createNoteAndComplete(
  props: SuggestionProps<WikiSuggestItem>,
  embed: boolean,
): Promise<void> {

  if (typeof window.markdownApi?.createWikiNote !== 'function') return
  const name = createNameOf(props)
  if (!name) return
  let result: WikiCreateNoteResult
  try {
    result = await window.markdownApi.createWikiNote({ target: name })
  } catch {
    return
  }
  if (!result.ok || props.editor.isDestroyed) return
  invalidateWikiNotes()
  const open = embed ? '![[' : '[['
  const text = `${open}${result.target}${querySuffixPart(props.query)}]]`
  insertCompletion(props.editor, props.range, text, embed)
}

function querySuffixPart(query: string): string {
  const name = queryNamePart(query)
  const suffix = query.slice(name.length)

  return suffix.replace(/\]\]/, '')
}

export function filterWikiNotes(entries: WikiNoteEntry[], query: string): WikiNoteEntry[] {
  const q = queryNamePart(query).trim().toLowerCase()
  if (!q) return entries
  return entries.filter(
    (entry) => entry.name.toLowerCase().includes(q) || entry.file.toLowerCase().includes(q),
  )
}

export function wikiQueryOpen(query: string): boolean {
  return !query.includes(']]')
}

function completionFor(entry: WikiNoteEntry, query: string, embed: boolean): string {
  const open = embed ? '![[' : '[['
  const suffix = querySuffixPart(query)
  return `${open}${entry.name}${suffix}]]`
}

function insertCompletion(editor: Editor, range: Range, text: string, embed: boolean): void {
  if (embed) {

    const from = range.from - 1
    editor
      .chain()
      .focus()
      .deleteRange({ from, to: range.to })
      .insertContentAt(from, [{ type: 'wikiEmbed', attrs: { raw: text } }])
      .run()
    return
  }
  editor
    .chain()
    .focus()
    .deleteRange(range)
    .insertContentAt(range.from, [{ type: 'text', text, marks: [{ type: 'wikiLink' }] }])
    .run()
}

export interface WikiSuggestState {
  items: WikiSuggestItem[]
  clientRect: DOMRect | null
  command: (item: WikiSuggestItem) => void

  createName: string

  create: () => void
}

export interface WikiSuggestController {
  onOpen(state: WikiSuggestState): void
  onUpdate(state: WikiSuggestState): void
  onKeyDown(event: KeyboardEvent): boolean
  onClose(): void
}

const cache = new Map<string, WikiNoteEntry>()
let cacheAt = 0
let inflight: Promise<void> | null = null

const CACHE_TTL_MS = 15_000

export function refreshWikiNotes(): void {
  if (inflight) return
  if (cache.size > 0 && Date.now() - cacheAt < CACHE_TTL_MS) return

  if (typeof window.markdownApi?.listWikiNotes !== 'function') return
  inflight = window.markdownApi
    .listWikiNotes()
    .then((entries) => {
      cache.clear()
      for (const entry of entries) cache.set(entry.path, entry)
      cacheAt = Date.now()
    })
    .catch(() => undefined)
    .finally(() => {
      inflight = null
    })
}

export function invalidateWikiNotes(): void {
  cache.clear()
  cacheAt = 0
  refreshWikiNotes()
}

export function wikiSuggestItems(query: string): WikiNoteEntry[] {
  return filterWikiNotes([...cache.values()], query)
}

interface WikiSuggestOptions {
  controller: WikiSuggestController | null

  getDocumentPath?: () => string
}

export const WikiSuggest = Extension.create<WikiSuggestOptions>({
  name: 'wikiSuggest',

  addOptions() {
    return { controller: null, getDocumentPath: () => '' }
  },

  onBeforeCreate() {
    refreshWikiNotes()
  },

  addProseMirrorPlugins() {
    const getController = () => this.options.controller

    let visibleItems: WikiSuggestItem[] = []

    let visibleCreateName = ''

    const offeredCreateName = (props: SuggestionProps<WikiSuggestItem>): string =>
      props.query.includes('#') ? '' : createNameOf(props)
    const toState = (props: SuggestionProps<WikiSuggestItem>): WikiSuggestState => {
      const embed = embedPrefixBefore(props.editor, props.range) === '!'
      return {
        items: props.items,
        clientRect: props.clientRect?.() ?? null,
        command: (item) => props.command(item),
        createName: offeredCreateName(props),
        create: () => void createNoteAndComplete(props, embed),
      }
    }
    return [
      Suggestion<WikiSuggestItem>({
        editor: this.editor,

        char: '[[',

        pluginKey: new PluginKey('wikiSuggest'),

        allowedPrefixes: ['!', ' '],
        allowSpaces: true,

        allow: ({ state, range }) =>
          wikiQueryOpen(state.doc.textBetween(range.from, range.to, ' ')),
        minQueryLength: 0,
        items: ({ query }) => {
          if (!query.includes('#')) {
            refreshWikiNotes()
            return wikiSuggestItems(query).map((entry) => ({ kind: 'note', entry }))
          }
          const name = queryNamePart(query)
          const fragment = queryFragmentPart(query)

          if (!name.trim()) return docFragmentItems(this.editor.state.doc, fragment)
          return fetchWikiHeads(() => this.options.getDocumentPath?.() ?? '', name.trim()).then(
            (entries) => filterWikiHeads(entries, fragment),
          )
        },
        command: ({ editor, range, props: item }) => {
          const embed = embedPrefixBefore(editor, range) === '!'

          const query = editor.state.doc.textBetween(range.from, range.to, undefined, '\ufffc')
          let text: string
          if (item.kind === 'note') {
            text = completionFor(item.entry, query, embed)
          } else {
            const name = queryNamePart(query)
            const frag = item.kind === 'block' ? `^${item.id}` : item.text

            const bar = query.indexOf('|')
            const alias = bar < 0 ? '' : query.slice(bar).replace(/\]\]/, '')
            text = `${embed ? '!' : ''}${name}#${frag}${alias}]]`
          }
          insertCompletion(editor, range, text, embed)
        },
        render: () => ({
          onStart: (props) => {
            visibleItems = props.items
            visibleCreateName = offeredCreateName(props)
            getController()?.onOpen(toState(props))
          },
          onUpdate: (props) => {
            visibleItems = props.items
            visibleCreateName = offeredCreateName(props)
            getController()?.onUpdate(toState(props))
          },
          onKeyDown: (props) => {

            // must not fall through to the document either
            if (visibleItems.length === 0 && !visibleCreateName) return false
            return getController()?.onKeyDown(props.event) ?? false
          },
          onExit: () => {
            visibleItems = []
            visibleCreateName = ''
            getController()?.onClose()
          },
        }),
      }),
    ]
  },
})
