const stop = new Set(
  '的 了 的是 一个 以及 我们 这个 还是 相关 为什么 什么 如何 怎样 可以 哪些 问题 是 对 在 为 和 与 the and for from with what this that how are was of to an a is in'.split(
    ' ',
  ),
)
function words(text: string): string[] {
  const tokens = Array.from(
    new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text),
    (w) => (w.isWordLike ? w.segment.toLocaleLowerCase() : ''),
  )
  return tokens.filter((w) => w.length >= 2 && !stop.has(w) && !/^\d+$/.test(w))
}
export function draftKeywords(paragraphs: string[]): string {
  const frequency = new Map<string, number>()
  for (const p of paragraphs.slice(0, 30))
    for (const term of words(p.slice(0, 400))) frequency.set(term, (frequency.get(term) ?? 0) + 1)
  return [...frequency]
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5)
    .map(([w]) => w)
    .join(' ')
}
export function closestPassage(topic: string, paragraphs: string[]) {
  const terms = new Set(words(topic))
  let best = '',
    count = 0
  for (const p of paragraphs.slice(0, 500)) {
    const common = new Set(words(p).filter((w) => terms.has(w))).size
    if (common > count) {
      best = p
      count = common
    }
  }
  return { passage: best, score: count }
}
export function candidateMaterialMatch(topic: string, paragraphs: string[]) {
  const closest = closestPassage(topic, paragraphs)
  const related = new Set(words(closest.passage))
  const toVerify = [...new Set(words(topic))].filter(term => !related.has(term)).slice(0, 4)
  return { ...closest, toVerify }
}

/** Rank whole, unique, editable quotes locally. Send only the passages confirmed in the preview. */
export function priorityGapPassages(topic: string, paragraphs: string[], excluded: ReadonlySet<string> = new Set()): string[] {
  const terms = new Set(words(topic).filter(word => !/^(?:should|would|could|will|must|be|been|being|can)$/.test(word)))
  const counts = new Map<string, number>()
  for (const paragraph of paragraphs) counts.set(paragraph, (counts.get(paragraph) ?? 0) + 1)
  const ranked = paragraphs.flatMap((paragraph, index) => {
    if (!paragraph.trim() || paragraph.length > MAX_GAP_PASSAGE_LENGTH || /[\r\n]/.test(paragraph)
      || counts.get(paragraph) !== 1 || excluded.has(paragraph)) return []
    const matches = new Set(words(paragraph).filter(word => terms.has(word))).size
    const hasClaim = /\d|(?:提升|应该|必须|证明|因此|效果|结果|说明)|\b(?:improve[sd]?|should|prove[sd]?|therefore|results?|effective)\b/i.test(paragraph)
    return [{ paragraph, index, score: matches * 2 + Number(hasClaim) }]
  }).sort((left, right) => right.score - left.score || left.index - right.index)
  const selected: string[] = []
  let total = 0
  for (const { paragraph } of ranked) {
    if (selected.length === MAX_GAP_PASSAGES) break
    if (total + paragraph.length > MAX_GAP_BATCH_LENGTH) continue
    selected.push(paragraph)
    total += paragraph.length
  }
  return selected
}

export function newUnverifiedFacts(after: string, materials: string[]) {
  const source = materials.join('\n')
  const numbers = (s: string) =>
    s.match(
      /[-+]?(?:\d+(?:[.,]\d+)*)(?:\s*[%％]|个百分点|倍|天|人|例)?|[一二三四五六七八九十百千万]+(?:天|人|倍|例|次)/g,
    ) ?? []
  const evidence = new Set(numbers(source))
  const unsupported = numbers(after).filter((n) => !evidence.has(n))
  if (
    /我(?:们)?(?:亲自|亲身|实测|测得|发现)|\b(?:I|we) (?:personally|measured|observed|tested)\b/i.test(
      after,
    ) &&
    !/我(?:们)?(?:亲自|亲身|实测|测得|发现)|\b(?:I|we) (?:personally|measured|observed|tested)\b/i.test(
      source,
    )
  )
    unsupported.push('first-person observation')
  return [...new Set(unsupported)]
}
import { MAX_GAP_BATCH_LENGTH, MAX_GAP_PASSAGE_LENGTH, MAX_GAP_PASSAGES } from './zhihu-writing'
