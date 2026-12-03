export interface DateFormatParts {
  date: boolean
  time: boolean
  seconds: boolean

  elapsed: boolean

  elapsedUnit?: 'h' | 'm' | 's'

  elapsedMinutes?: boolean
}

const DATE_ONLY: DateFormatParts = { date: true, time: false, seconds: false, elapsed: false }
const DATE_TIME: DateFormatParts = { date: true, time: true, seconds: false, elapsed: false }
const TIME_ONLY: DateFormatParts = { date: false, time: true, seconds: false, elapsed: false }
const TIME_SECONDS: DateFormatParts = { date: false, time: true, seconds: true, elapsed: false }
const ELAPSED: DateFormatParts = {
  date: false,
  time: true,
  seconds: true,
  elapsed: true,
  elapsedUnit: 'h',
}

const BUILTIN: ReadonlyMap<number, DateFormatParts> = new Map<number, DateFormatParts>([
  [14, DATE_ONLY],
  [15, DATE_ONLY],
  [16, DATE_ONLY],
  [17, DATE_ONLY],
  [18, TIME_ONLY],
  [19, TIME_SECONDS],
  [20, TIME_ONLY],
  [21, TIME_SECONDS],
  [22, DATE_TIME],
  ...[27, 28, 29, 30, 31, 34, 35, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58].map(
    (id): [number, DateFormatParts] => [id, DATE_ONLY],
  ),
  [32, TIME_ONLY],
  [33, TIME_SECONDS],
  [45, TIME_SECONDS],
  [46, ELAPSED],
  [47, TIME_SECONDS],
])

export function builtinDateFormat(numFmtId: number): DateFormatParts | null {
  return BUILTIN.get(numFmtId) ?? null
}

function firstFormatSectionTokens(code: string): string {
  let quoted = false
  let tokens = ''
  for (let i = 0; i < code.length; i++) {
    const char = code[i]
    if (char === '\\' || (!quoted && (char === '_' || char === '*'))) {
      i++
    } else if (char === '"') {
      quoted = !quoted
    } else if (char === ';' && !quoted) {
      return tokens
    } else if (!quoted) {
      tokens += char
    }
  }
  return tokens
}

export function classifyFormatCode(code: string): DateFormatParts | null {
  const section = firstFormatSectionTokens(code)
  if (/general/i.test(section) && !/[ydhs]/i.test(section.replace(/general/gi, ''))) return null
  let elapsed = false
  let elapsedMinutes = false
  let elapsedUnit: 'h' | 'm' | 's' | undefined
  const stripped = section

    .replace(/\[(h+|m+|s+)\]/gi, (_all, token: string) => {
      elapsed = true
      elapsedUnit ??= token[0].toLowerCase() as 'h' | 'm' | 's'
      if (/^m/i.test(token)) elapsedMinutes = true
      return token
    })
    .replace(/\[[^\]]*\]/g, '')
    .toLowerCase()
  const hasAmPm = /am\/pm|a\/p/.test(stripped)
  const body = stripped.replace(/am\/pm|a\/p/g, '')
  const hasY = body.includes('y')
  const hasD = body.includes('d')
  const hasH = body.includes('h') || hasAmPm
  const hasS = body.includes('s')
  const hasM = body.includes('m')
  if (!hasY && !hasD && !hasH && !hasS && !hasM) return null

  const minuteM = hasM && (elapsedMinutes || /h\s*[:.\-/]?\s*m|m\s*[:.\-/]?\s*s/.test(body))
  const date = hasY || hasD || (hasM && !minuteM)
  const time = hasH || hasS || minuteM || elapsed
  if (!date && !time) return null
  return {
    date,
    time,
    seconds: hasS,
    elapsed: elapsed && !date,
    elapsedUnit: elapsed && !date ? elapsedUnit : undefined,
    elapsedMinutes: elapsed && !date && elapsedUnit === 'h' ? minuteM : undefined,
  }
}

function pad(n: number, width = 2): string {
  return String(n).padStart(width, '0')
}

export function formatSerial(
  serial: number,
  parts: DateFormatParts,
  date1904: boolean,
): string | null {
  if (!Number.isFinite(serial)) return null
  if (parts.elapsed) {
    if (serial < 0) return null
    const total = Math.round(serial * 86400)

    if (parts.elapsedUnit === 'm') {
      const mm = Math.floor(total / 60)
      return parts.seconds ? `${mm}:${pad(total % 60)}` : String(mm)
    }
    if (parts.elapsedUnit === 's') return String(total)
    const h = Math.floor(total / 3600)
    if (parts.elapsedMinutes === false) return String(h)
    const m = Math.floor((total % 3600) / 60)
    if (!parts.seconds) return `${h}:${pad(m)}`
    return `${h}:${pad(m)}:${pad(total % 60)}`
  }
  if (serial < 0) return null
  let days = Math.floor(serial)
  let secs = parts.time ? Math.round((serial - days) * 86400) : 0
  if (secs >= 86400) {
    days += 1
    secs = 0
  }
  const timeText = parts.time
    ? `${pad(Math.floor(secs / 3600))}:${pad(Math.floor((secs % 3600) / 60))}${parts.seconds ? `:${pad(secs % 60)}` : ''}`
    : ''
  if (!parts.date) return timeText
  let dateText: string
  if (!date1904 && days === 60) {
    dateText = '1900-02-29'
  } else {
    if (!date1904 && days === 0) return null

    const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
    const shift = !date1904 && days < 60 ? 1 : 0
    const d = new Date(epoch + (days + shift) * 86400000)
    dateText = `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`
  }
  return timeText ? `${dateText} ${timeText}` : dateText
}
