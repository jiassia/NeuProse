import type { HomeWeather } from '../../shared/home-api'

type SunHours = Pick<HomeWeather, 'sunrise' | 'sunset'>
const lunar = new Intl.DateTimeFormat('en-u-ca-chinese', { month: 'numeric', day: 'numeric' })

export function festival(date: Date) {
  const day = (date.getMonth() + 1) * 100 + date.getDate()
  if (day === 1231 || day === 101) return 'new-year'
  if (day === 1224 || day === 1225) return 'christmas'
  const parts = lunar.formatToParts(date)
  const month = parts.find(part => part.type === 'month')?.value
  const lunarDay = Number(parts.find(part => part.type === 'day')?.value)
  if (month === '1' && (lunarDay <= 7 || lunarDay === 15)) return 'lanterns'
  if (month === '8' && lunarDay === 15) return 'mid-autumn'
  return 'ordinary'
}

const clamp = (n: number) => Math.max(0, Math.min(1, n))

// Overlap the two arcs at the horizon. Neither body jumps across the sky at twilight.
export function daylight(minutes: number, { sunrise = 360, sunset = 1080 }: SunHours = {}) {
  const span = sunset - sunrise
  const sun = clamp((minutes - sunrise) / span)
  const moon = clamp((minutes < sunrise ? minutes + 1440 - sunset : minutes - sunset) / (1440 - span))
  const distance = Math.min(minutes - sunrise, sunset - minutes)
  const blend = clamp((distance + 44) / 88)
  const light = blend * blend * (3 - 2 * blend)
  const warmth = clamp(1 - Math.abs(distance - 12) / 115)
  const phase = distance < 0 ? 'night' : warmth === 0 ? 'day' : sun < .5 ? 'dawn' : 'dusk'
  return { phase, light, warmth, sun, moon }
}
