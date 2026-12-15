const wordSegments = new Intl.Segmenter('und', { granularity: 'word' })
const cjk = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/gu

export const ACADEMIC_NOTE_LABELS = {
  en: { heading: 'Rehearsal and sources', duration: 'Estimated speaking time' },
  zh: { heading: '排练与来源', duration: '预计讲述时长' },
  'zh-TW': { heading: '排練與來源', duration: '預估講述時間' },
} as const

const academicSections = Object.values(ACADEMIC_NOTE_LABELS).map(
  ({ heading, duration }) => new RegExp('(?:^|\\n)' + heading + '\\n' + duration + ' ', 'g'),
)

export function estimateNotesSeconds(notes: string): number | null {
  // Rehearsal questions and source locators are outside the spoken script.
  let end = -1
  for (const section of academicSections) {
    for (const match of notes.matchAll(section)) end = Math.max(end, match.index)
  }
  const spoken = end < 0 ? notes : notes.slice(0, end)
  const text = spoken.replace(/^.{0,512}: (?:source|request):[^\s]+\s*$/gm, '')
  const characters = text.match(cjk)?.length ?? 0
  let words = 0
  for (const token of wordSegments.segment(text.replace(cjk, ' '))) {
    if (token.isWordLike) words++
  }
  return words || characters ? Math.ceil(60 * (words / 130 + characters / 220)) : null
}

export function speakingPlan(
  pages: readonly { slideId: string; notes: string }[],
  minutes: number | null,
) {
  const estimates = pages.map((page) => ({
    slideId: page.slideId,
    seconds: estimateNotesSeconds(page.notes),
  }))
  const seconds = estimates.reduce((sum, item) => sum + (item.seconds ?? 0), 0)
  const over = minutes !== null && minutes > 0 ? Math.max(0, Math.ceil(seconds - minutes * 60)) : 0
  return {
    estimates,
    seconds,
    over,
    missing: estimates.filter((item) => item.seconds === null).length,
    longest: over
      ? estimates.reduce((a, b) => ((b.seconds ?? 0) > (a.seconds ?? 0) ? b : a)).slideId
      : null,
  }
}
