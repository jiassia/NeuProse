// A planning assumption for spoken notes. Slides without a script have unknown duration.
const wordSegments = new Intl.Segmenter('und', { granularity: 'word' })
const cjk = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/gu

export function estimateNotesSeconds(notes: string): number | null {
  // Generated notes end with host source locators, which are not part of the talk.
  const text = notes.replace(/^.{0,512}: (?:source|request):[^\s]+\s*$/gm, '')
  const characters = text.match(cjk)?.length ?? 0
  let words = 0
  for (const token of wordSegments.segment(text.replace(cjk, ' '))) {
    if (token.isWordLike) words++
  }
  return words || characters ? Math.ceil(60 * (words / 130 + characters / 220)) : null
}

export function speakingPlan(pages: readonly { slideId: string; notes: string }[], minutes: number | null) {
  const estimates = pages.map(page => ({ slideId: page.slideId, seconds: estimateNotesSeconds(page.notes) }))
  const seconds = estimates.reduce((sum, item) => sum + (item.seconds ?? 0), 0)
  const over = minutes !== null && minutes > 0 ? Math.max(0, Math.ceil(seconds - minutes * 60)) : 0
  return { estimates, seconds, over, missing: estimates.filter(item => item.seconds === null).length,
    longest: over ? estimates.reduce((a, b) => (b.seconds ?? 0) > (a.seconds ?? 0) ? b : a).slideId : null }
}
