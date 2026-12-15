import type { DrawingInput } from '../shared/ipc'

export const PDFJS_ANNOT_TEXT = 1

export type NoteInput = Extract<DrawingInput, { kind: 'note' }>

export interface SavedNoteAnnot {
  pageIndex: number
  hasAppearance?: boolean

  objNum: number
  type: 'note'
  rect: [number, number, number, number]

  color: [number, number, number] | null

  author: string
  contents: string

  timeMs: number | null

  inReplyTo: number | null
}

export interface NoteThreadItem {

  key: string
  saved: SavedNoteAnnot | null

  pendingId: string | null
  author: string
  contents: string
  timeMs: number | null
  color: [number, number, number] | null
  at: [number, number]
  replies: NoteThreadItem[]
}

export const savedNoteKey = (objNum: number): string => `S${objNum}`
export const pendingNoteKey = (id: string): string => `P${id}`

const daysInMonth = (year: number, month: number): number => {
  const d = new Date(0)
  d.setUTCFullYear(year, month + 1, 0)
  return d.getUTCDate()
}

export function parsePdfDate(s: string | null | undefined): number | null {
  if (!s) return null
  const m =
    /^D:(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?(?:([+\-Z])(?:(\d{2})'?(\d{2})?'?)?)?/.exec(
      s.trim(),
    )
  if (!m) return null
  const [, y, mo, d, h, mi, se, tzSign, tzH, tzM] = m
  const year = Number(y)
  const month = Number(mo ?? '1') - 1
  const day = Number(d ?? '1')
  const hour = Number(h ?? '0')
  const min = Number(mi ?? '0')
  const sec = Number(se ?? '0')
  if (
    month < 0 ||
    month > 11 ||
    day < 1 ||
    day > daysInMonth(year, month) ||
    hour > 23 ||
    min > 59 ||
    sec > 59
  )
    return null
  let ms = Date.UTC(year, month, day, hour, min, sec)
  if (tzSign === '+' || tzSign === '-') {
    const offMin = Number(tzH ?? '0') * 60 + Number(tzM ?? '0')
    ms += (tzSign === '+' ? -1 : 1) * offMin * 60_000
  } else if (tzSign !== 'Z') {

    ms = new Date(year, month, day, hour, min, sec).getTime()
  }
  return Number.isFinite(ms) ? ms : null
}

export interface PdfJsAnnotData {
  id: string
  hasAppearance?: boolean
  annotationType: number
  rect: number[]
  color?: { [i: number]: number; length: number } | null
  titleObj?: { str: string } | null
  contentsObj?: { str: string } | null
  creationDate?: string | null
  modificationDate?: string | null
  inReplyTo?: string | null
  replyType?: string
  hidden?: boolean
}

export function toSavedNote(a: PdfJsAnnotData, pageIndex: number): SavedNoteAnnot | null {
  if (a.annotationType !== PDFJS_ANNOT_TEXT || a.hidden) return null
  if (a.replyType === 'Group') return null
  const objNum = /^(\d+)R$/.exec(a.id)
  if (!objNum || !Array.isArray(a.rect) || a.rect.length !== 4) return null
  const parent = a.inReplyTo ? /^(\d+)R$/.exec(a.inReplyTo) : null
  const color =
    a.color && a.color.length >= 3
      ? ([a.color[0]! / 255, a.color[1]! / 255, a.color[2]! / 255] as [number, number, number])
      : null
  return {
    pageIndex,
    hasAppearance: a.hasAppearance,
    objNum: Number(objNum[1]),
    type: 'note',
    rect: [a.rect[0]!, a.rect[1]!, a.rect[2]!, a.rect[3]!],
    color,
    author: a.titleObj?.str ?? '',
    contents: a.contentsObj?.str ?? '',
    timeMs: parsePdfDate(a.creationDate) ?? parsePdfDate(a.modificationDate),
    inReplyTo: parent ? Number(parent[1]) : null,
  }
}

const byTime = (a: NoteThreadItem, b: NoteThreadItem): number => {
  if (a.timeMs === null && b.timeMs === null) return 0
  if (a.timeMs === null) return 1
  if (b.timeMs === null) return -1
  return a.timeMs - b.timeMs
}

export function buildNoteThreads(
  saved: SavedNoteAnnot[],
  pending: { id: string; input: NoteInput }[],
): NoteThreadItem[] {
  const savedItems = new Map<number, NoteThreadItem>()
  for (const s of saved) {
    savedItems.set(s.objNum, {
      key: savedNoteKey(s.objNum),
      saved: s,
      pendingId: null,
      author: s.author,
      contents: s.contents,
      timeMs: s.timeMs,
      color: s.color,
      at: [s.rect[0], Math.max(s.rect[1], s.rect[3])],
      replies: [],
    })
  }
  const roots: NoteThreadItem[] = []
  const attached = new Set<number>()
  for (const s of saved) {
    const item = savedItems.get(s.objNum)!
    const parent = s.inReplyTo !== null ? savedItems.get(s.inReplyTo) : undefined
    if (parent && parent !== item) {
      parent.replies.push(item)
      attached.add(s.objNum)
    } else {
      roots.push(item)
    }
  }

  const reachable = new Set<string>()
  const sweep = (seeds: readonly NoteThreadItem[]): void => {
    const stack = [...seeds]
    while (stack.length) {
      const item = stack.pop()!
      if (reachable.has(item.key)) continue
      reachable.add(item.key)
      for (const r of item.replies) stack.push(r)
    }
  }
  sweep(roots)
  for (const objNum of attached) {
    const item = savedItems.get(objNum)!
    if (reachable.has(item.key)) continue
    for (const other of savedItems.values()) {
      if (other !== item) other.replies = other.replies.filter((r) => r !== item)
    }
    roots.push(item)
    sweep([item])
  }

  const pendingItems = new Map<string, NoteThreadItem>()
  for (const p of pending) {
    pendingItems.set(p.id, {
      key: pendingNoteKey(p.id),
      saved: null,
      pendingId: p.id,
      author: p.input.author ?? '',
      contents: p.input.contents,
      timeMs: p.input.createdMs ?? null,
      color: p.input.color,
      at: p.input.at,
      replies: [],
    })
  }
  for (const p of pending) {
    const item = pendingItems.get(p.id)!
    const parent = p.input.replyToLocalId
      ? pendingItems.get(p.input.replyToLocalId)
      : p.input.replyToSaved
        ? savedItems.get(p.input.replyToSaved.objNum)
        : undefined
    if (parent && parent !== item) parent.replies.push(item)
    else roots.push(item)
  }

  const sortStack: NoteThreadItem[] = [...roots]
  while (sortStack.length) {
    const item = sortStack.pop()!
    item.replies.sort(byTime)
    for (const r of item.replies) sortStack.push(r)
  }
  return roots
}

export function visibleNoteThreads(
  saved: SavedNoteAnnot[],
  pending: { id: string; input: NoteInput }[],
  deletedObjNums: ReadonlySet<number>,
  editedContents: ReadonlyMap<number, string>,
): NoteThreadItem[] {
  const roots = buildNoteThreads(
    saved.filter((a) => !deletedObjNums.has(a.objNum)),
    pending,
  )
  if (editedContents.size > 0) {
    for (const root of roots) {
      for (const { item } of flattenThread(root)) {
        const text = item.saved ? editedContents.get(item.saved.objNum) : undefined
        if (text !== undefined) item.contents = text
      }
    }
  }
  return roots
}

export function flattenThread(root: NoteThreadItem): { item: NoteThreadItem; depth: number }[] {
  const out: { item: NoteThreadItem; depth: number }[] = []

  const stack: { item: NoteThreadItem; depth: number }[] = [{ item: root, depth: 0 }]
  while (stack.length) {
    const node = stack.pop()!
    out.push(node)
    const depth = node.depth + 1
    for (let i = node.item.replies.length - 1; i >= 0; i--) {
      stack.push({ item: node.item.replies[i]!, depth })
    }
  }
  return out
}

export function threadSubtree(item: NoteThreadItem): {
  saved: SavedNoteAnnot[]
  pendingIds: string[]
} {
  const saved: SavedNoteAnnot[] = []
  const pendingIds: string[] = []
  for (const { item: node } of flattenThread(item)) {
    if (node.saved) saved.push(node.saved)
    if (node.pendingId !== null) pendingIds.push(node.pendingId)
  }
  return { saved, pendingIds }
}

export function findThreadRoot(roots: NoteThreadItem[], key: string): NoteThreadItem | null {
  for (const root of roots) {
    if (flattenThread(root).some(({ item }) => item.key === key)) return root
  }
  return null
}
