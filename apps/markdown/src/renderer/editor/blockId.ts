import { Extension } from '@tiptap/core'
import { NodeSelection, Plugin, PluginKey } from '@tiptap/pm/state'
import type { EditorState, Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { Node as PmNode, ResolvedPos } from '@tiptap/pm/model'

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    blockLink: {

      copyBlockLink: () => ReturnType
    }
  }
}

const TRAILING_ID_RE = /(?:^|\s)\^([A-Za-z0-9-]+)\s*$/

const LONE_ID_RE = /^\s*\^([A-Za-z0-9-]+)\s*$/

const ID_ALPHABET = 'abcdefghijklmnopqrstuvwxyz0123456789'

const ID_LENGTH = 6

export function blockIds(doc: PmNode): Set<string> {
  const ids = new Set<string>()
  doc.descendants((node) => {
    if (!node.isTextblock) return
    const match = TRAILING_ID_RE.exec(node.textContent)
    if (match) ids.add(match[1]!.toLowerCase())
  })
  return ids
}

function randomId(): string {
  const bytes = new Uint8Array(ID_LENGTH)
  globalThis.crypto.getRandomValues(bytes)
  let out = ''
  for (const byte of bytes) out += ID_ALPHABET[byte % ID_ALPHABET.length]
  return out
}

function freshId(doc: PmNode): string {
  const taken = blockIds(doc)
  for (;;) {
    const id = randomId()
    if (!taken.has(id)) return id
  }
}

export function noteNameOf(path: string): string {
  return path.replace(/^.*[/\\]/, '').replace(/\.[^.]+$/, '')
}

export interface BlockLinkPlan {

  link: string

  write?: (tr: Transaction) => void
}

function hasContent(block: PmNode): boolean {
  let found = false
  block.forEach((child) => {
    if (!child.isText || /\S/.test(child.text ?? '')) found = true
  })
  return found
}

function containerDepth($pos: ResolvedPos): number {
  for (let depth = 1; depth <= $pos.depth; depth++) {
    const name = $pos.node(depth).type.name
    if (name === 'table' || name === 'blockquote') return depth
  }
  return -1
}

export function planBlockLink(state: EditorState, noteName: string): BlockLinkPlan | null {
  const { selection } = state
  const prefix = `[[${noteName}#`
  const { $from } = selection

  const container = containerDepth($from)
  if (container > 0) {
    return lonePlan(state, $from.before(container), $from.node(container), prefix)
  }

  if (selection instanceof NodeSelection && selection.node.isBlock) {
    return lonePlan(state, selection.from, selection.node, prefix)
  }
  const block = $from.parent
  if (!block.isTextblock) return null

  if (block.type.name === 'codeBlock') {
    return lonePlan(state, $from.before(), block, prefix)
  }
  if (block.type.name === 'heading') {
    const title = block.textContent.replace(/\s+/g, ' ').trim()

    if (title && !/[[\]|]/.test(title)) return { link: `${prefix}${title}]]` }
  }

  const text = block.textContent
  const existing = TRAILING_ID_RE.exec(text)
  if (existing) return { link: `${prefix}^${existing[1]}]]` }
  if (!hasContent(block)) return null

  const id = freshId(state.doc)
  const marker = `${text && !/\s$/.test(text) ? ' ' : ''}^${id}`
  const end = $from.end()
  return {
    link: `${prefix}^${id}]]`,

    write: (tr) => tr.insert(end, state.schema.text(marker)),
  }
}

function lonePlan(state: EditorState, pos: number, block: PmNode, prefix: string): BlockLinkPlan {
  const after = pos + block.nodeSize
  const next = state.doc.resolve(after).nodeAfter
  if (next?.type.name === 'paragraph') {
    const existing = LONE_ID_RE.exec(next.textContent)
    if (existing) return { link: `${prefix}^${existing[1]}]]` }
  }
  const id = freshId(state.doc)
  const paragraph = state.schema.nodes.paragraph!.create(null, state.schema.text(`^${id}`))
  return { link: `${prefix}^${id}]]`, write: (tr) => tr.insert(after, paragraph) }
}

function markerDecorations(doc: PmNode): Decoration[] {
  const out: Decoration[] = []
  doc.descendants((node, pos) => {

    if (!node.isTextblock || node.type.name === 'codeBlock') return
    const match = /(?:^|\s)(\^[A-Za-z0-9-]+)(\s*)$/.exec(node.textContent)
    const last = node.lastChild
    if (!match || !last?.isText) return
    const marker = match[1]!
    const tail = match[2]!

    if (!last.text!.endsWith(marker + tail)) return
    const end = pos + node.nodeSize - 1 - tail.length
    out.push(Decoration.inline(end - marker.length, end, { class: 'md-block-id' }))
  })
  return out
}

export const blockIdMarkerKey = new PluginKey<DecorationSet>('blockIdMarkers')

export interface BlockLinkOptions {

  getDocumentPath(): string

  onCopied(link: string): void

  onNothing(): void

  write(text: string): Promise<void> | void
}

export const BlockLink = Extension.create<BlockLinkOptions>({
  name: 'blockLink',

  addOptions() {
    return {
      getDocumentPath: () => '',
      onCopied: () => {},
      onNothing: () => {},
      write: (text) => navigator.clipboard.writeText(text),
    }
  },

  addCommands() {
    return {
      copyBlockLink:
        () =>
        ({ state, tr, dispatch }) => {
          const plan = planBlockLink(state, noteNameOf(this.options.getDocumentPath()))
          if (!plan) {
            if (dispatch) this.options.onNothing()
            return false
          }
          if (!dispatch) return true
          plan.write?.(tr)
          Promise.resolve(this.options.write(plan.link)).then(
            () => this.options.onCopied(plan.link),
            () => {},
          )
          return true
        },
    }
  },

  addKeyboardShortcuts() {
    return {
      'Mod-Shift-l': () => this.editor.commands.copyBlockLink(),
    }
  },

  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key: blockIdMarkerKey,
        state: {
          init: (_config, state) => DecorationSet.create(state.doc, markerDecorations(state.doc)),
          apply: (tr, old) =>
            tr.docChanged ? DecorationSet.create(tr.doc, markerDecorations(tr.doc)) : old,
        },
        props: {
          decorations: (state) => blockIdMarkerKey.getState(state),
        },
      }),
    ]
  },
})
