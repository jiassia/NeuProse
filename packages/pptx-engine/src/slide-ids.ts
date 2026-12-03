const SLIDE_ID_MIN = 256
const SLIDE_ID_MAX = 2147483647

export function nextSlideId(presXml: string): number {
  const used = new Set<number>()
  for (const m of presXml.matchAll(/<p:sldId\s[^>]*\bid=(?:"(\d+)"|'(\d+)')/g)) {

    const n = Number(m[1] ?? m[2])
    if (Number.isSafeInteger(n) && n >= SLIDE_ID_MIN && n <= SLIDE_ID_MAX) used.add(n)
  }

  let max = SLIDE_ID_MIN - 1
  for (const n of used) if (n > max) max = n
  let id = max + 1
  if (id > SLIDE_ID_MAX) {
    id = SLIDE_ID_MIN
    while (used.has(id)) {
      id++
      if (id > SLIDE_ID_MAX) throw new Error('pptx: slide id space exhausted')
    }
  }
  return id
}
