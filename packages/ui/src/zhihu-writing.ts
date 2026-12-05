export interface WritingSource {
  id: string
  title: string
  excerpt: string
  url?: string
  author?: string
  origin: 'official' | 'manual' | 'attachment'
  coverage: string
  kind?: string
  publishedAt?: string
  remoteId?: string
  fetchedAt: string
  anchor?: string
}
export interface WritingReview {
  id: string
  questionUrl: string
  before: string
  after: string
  reason: string
  basis: string[]
  evidence: string
  evidenceState?: 'supported' | 'summary' | 'missing' | 'conflict'
  origin: 'author' | 'model'
  version: string
  status: 'pending' | 'accepted' | 'rejected' | 'restored'
  batchId?: string
  priority?: number
}
export interface WritingTask {
  question: { title: string; url: string; origin: 'manual' | 'official' } | null
  sources: WritingSource[]
  reviews: WritingReview[]
}
export interface WritingContext {
  id: string
  revision: number
  mirror: boolean
  title: string
  directory: string
  output?: string
  task: WritingTask
}
export interface WritingSurface {
  read(): { text: string; passages: string[] }
  locate(quote: string): boolean
  replace(before: string, after: string): boolean
}
export const MAX_GAP_PASSAGES = 3
export const MAX_GAP_PASSAGE_LENGTH = 2400
export const MAX_GAP_BATCH_LENGTH = 6000
export const MAX_GAP_SOURCES = 8
export const MAX_GAP_EVIDENCE_LENGTH = 1800

export interface GapReviewRequest {
  requestId: string
  revision: number
  version: string
  passages: string[]
  sourceIds: string[]
  evidence: string
}
export interface GapReviewResult {
  reviews: WritingReview[]
  withheld: number
}

export function updateWritingReviewsAfterDecision(
  reviews: WritingReview[],
  review: WritingReview,
  status: Exclude<WritingReview['status'], 'pending'>,
  edit?: { previousVersion: string; currentVersion: string; currentPassages: string[] },
): WritingReview[] {
  const counts = new Map<string, number>()
  for (const passage of edit?.currentPassages ?? []) counts.set(passage, (counts.get(passage) ?? 0) + 1)
  return reviews.map((item) => {
    if (item.id === review.id) return { ...item, status }
    if (
      status !== 'rejected' && edit && review.batchId && item.batchId === review.batchId &&
      item.questionUrl === review.questionUrl && item.status === 'pending' &&
      item.version === edit.previousVersion && counts.get(item.before) === 1
    ) return { ...item, version: edit.currentVersion }
    return item
  })
}

export function orderedWritingReviews(reviews: WritingReview[], questionUrl: string): WritingReview[] {
  const matching = reviews.filter(review => review.questionUrl === questionUrl)
  const position = new Map<string, number>()
  matching.forEach((review, index) => position.set(review.batchId ?? review.id, index))
  return matching.sort((left, right) => {
    const status = Number(right.status === 'pending') - Number(left.status === 'pending')
    const recency = position.get(right.batchId ?? right.id)! - position.get(left.batchId ?? left.id)!
    return status || recency || (left.priority ?? 0) - (right.priority ?? 0)
  })
}

export interface WritingBridge {
  load(): Promise<WritingContext>
  store(id: string, revision: number, task: WritingTask): Promise<WritingContext>
  attachment(id: string, pageOrLine: string): Promise<WritingSource | null>
  suggest(
    id: string,
    paragraph: string,
    question: string,
    sources: WritingSource[],
    evidence: string,
    requestId?: string,
  ): Promise<{ after: string; reason: string }>
  reviewGaps(id: string, request: GapReviewRequest): Promise<GapReviewResult>
  cancelModelRequest(id: string, requestId: string): Promise<boolean>
  compose(id: string, revision: number, passages: string[], requestId?: string): Promise<string[]>
  exportDraft(
    id: string,
    revision: number,
    paragraphs: string[],
    choose: boolean,
    comparison?: { id: string; condition: string }[],
    composed?: string[],
  ): Promise<WritingContext | null>
  openFile(id: string, target: 'output' | 'original'): Promise<boolean>
  openSource(id: string, sourceId: string): Promise<boolean>
}
declare global {
  interface Window {
    zhihuWriting?: WritingBridge
  }
}

export function questionLink(value: string): string | undefined {
  try {
    const url = new URL(value)
    const match = /^\/question\/([1-9]\d{0,19})\/?$/.exec(url.pathname)
    if (
      url.protocol === 'https:' &&
      ['www.zhihu.com', 'zhihu.com'].includes(url.hostname) &&
      !url.port &&
      !url.username &&
      !url.password &&
      match
    )
      return 'https://www.zhihu.com/question/' + match[1]
  } catch {
    /* User input may still be incomplete. */
  }
  return undefined
}

export async function writingVersion(text: string): Promise<string> {
  const bytes = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text))
  return Array.from(new Uint8Array(bytes), (b) => b.toString(16).padStart(2, '0')).join('')
}

/** Ignore non-prose Markdown blocks when selecting review passages. Patches always use the untouched source. */
export function markdownPassages(source: string): string[] {
  const lines = source.replace(/^\uFEFF/, '').split(/\r\n?|\n/)
  const passages: string[] = []
  let front = lines[0] === '---',
    fence = '',
    math = false
  for (const [i, line] of lines.entries()) {
    if (front) {
      if (i && /^(---|\.\.\.)\s*$/.test(line)) front = false
      continue
    }
    if (fence) {
      if (line.trimStart().startsWith(fence) && line.trim().replaceAll(fence[0]!, '') === '')
        fence = ''
      continue
    }
    const marker = /^\s{0,3}(\x60{3,}|~{3,})/.exec(line)
    if (marker) {
      fence = marker[1]!
      continue
    }
    if (line.trim() === '$$') {
      math = !math
      continue
    }
    if (math || /^(?:\s{4}|\t|\s*#+ |[>|!]|\s*\||\s*\[.+?\]:|\s*<|\s*[-*_]{3,}\s*$)/.test(line))
      continue
    const text = line.trim()
    if (text && !/[\x60]|!\[|\]\(|^\$\$/.test(text)) passages.push(text)
  }
  const counts = new Map<string, number>()
  for (const p of passages) counts.set(p, (counts.get(p) ?? 0) + 1)
  return passages.filter((p) => counts.get(p) === 1 && source.indexOf(p) === source.lastIndexOf(p))
}
