import { get } from 'node:https'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import type { WebContents } from 'electron'
import { HOME_CHANNELS, type HomeWeather } from '../shared/home-api'

const WEATHER_URL = 'https://wttr.in/?format=j1'
const MAX_BYTES = 512 * 1024
const TIMEOUT_MS = 8000

const codes: Record<HomeWeather['condition'], number[]> = {
  clear: [113],
  cloud: [116, 119, 122],
  fog: [143, 248, 260],
  storm: [200, 386, 389, 392, 395],
  rain: [176, 185, 263, 266, 281, 284, 293, 296, 299, 302, 305, 308, 311, 314, 353, 356, 359],
  snow: [179, 182, 227, 230, 317, 320, 323, 326, 329, 332, 335, 338, 350, 362, 365, 368, 371, 374, 377],
}

function minutes(value: unknown): number | undefined {
  if (typeof value !== 'string') return
  const match = /^(\d{1,2}):([0-5]\d)\s*(AM|PM)$/i.exec(value.trim())
  if (!match) return
  const hour = Number(match[1])
  if (hour < 1 || hour > 12) return
  return (hour % 12) * 60 + Number(match[2]) + (match[3].toUpperCase() === 'PM' ? 720 : 0)
}

type Forecast = {
  current: HomeWeather
  days: Map<string, { sunrise: number; sunset: number }>
}

function parseForecast(data: unknown): Forecast | null {
  const raw = data as { current_condition?: unknown; weather?: unknown } | null
  const current = Array.isArray(raw?.current_condition) && raw.current_condition[0]
  if (!current) return null
  const temp: unknown = current.temp_C
  const code: unknown = current.weatherCode
  if (typeof temp !== 'number' && !(typeof temp === 'string' && /^-?\d+(\.\d+)?$/.test(temp))) return null
  if (typeof code !== 'number' && !(typeof code === 'string' && /^\d{3}$/.test(code))) return null
  const temperature = Number(temp)
  const condition = (Object.keys(codes) as HomeWeather['condition'][]).find(key => codes[key].includes(Number(code)))
  if (!condition || !Number.isFinite(temperature) || temperature < -100 || temperature > 70) return null

  // j1 supplies local civil times. Adding an offset or measuring elapsed time
  // since midnight would shift them on daylight-saving transition days.
  const days: Forecast['days'] = new Map()
  if (Array.isArray(raw?.weather)) {
    for (const day of raw.weather.slice(0, 3)) {
      if (typeof day?.date !== 'string' || !Array.isArray(day.astronomy)) continue
      const sunrise = minutes(day.astronomy[0]?.sunrise)
      const sunset = minutes(day.astronomy[0]?.sunset)
      if (sunrise !== undefined && sunset !== undefined && sunrise < sunset) {
        days.set(day.date, { sunrise, sunset })
      }
    }
  }
  return { current: { condition, temperature }, days }
}

// A fresh Node HTTPS connection has no Chromium cookies, auth session or
// automatic redirect handling. The deadline includes DNS, TLS and body reads.
function requestForecast(): Promise<Forecast | null> {
  return new Promise<Forecast | null>((resolve) => {
    const request = get(WEATHER_URL, { agent: false, headers: { Accept: 'application/json' } })
    const timer = setTimeout(() => {
      request.destroy()
      resolve(null)
    }, TIMEOUT_MS)
    const finish = (result: Forecast | null) => {
      clearTimeout(timer)
      resolve(result)
    }
    request.on('error', () => finish(null))
    request.once('response', (response) => {
      response.on('error', () => finish(null))
      response.once('aborted', () => finish(null))
      if (response.statusCode !== 200 || Number(response.headers['content-length']) > MAX_BYTES) {
        response.destroy()
        finish(null)
        return
      }
      const chunks: Buffer[] = []
      let size = 0
      response.on('data', (chunk: Buffer) => {
        size += chunk.length
        if (size > MAX_BYTES) {
          response.destroy()
          finish(null)
          return
        }
        chunks.push(chunk)
      })
      response.once('end', () => {
        try {
          finish(parseForecast(JSON.parse(Buffer.concat(chunks).toString('utf8'))))
        } catch {
          finish(null)
        }
      })
    })
  }).catch(() => null)
}

function createWeatherReader() {
  let pending: Promise<Forecast | null> | undefined
  let cached: Forecast | null = null
  let expires = 0
  return async (): Promise<HomeWeather | null> => {
    if (Date.now() >= expires) {
      pending ??= requestForecast().then(result => {
        cached = result
        expires = Date.now() + (result ? 30 * 60_000 : 60_000)
        pending = undefined
        return result
      })
      await pending
    }
    if (!cached) return null
    // A 30-minute cache entry can straddle local midnight.
    const now = new Date()
    const date = [now.getFullYear(), now.getMonth() + 1, now.getDate()].map(n => String(n).padStart(2, '0')).join('-')
    return { ...cached.current, ...cached.days.get(date) }
  }
}

export function installHomeWeather(contents: WebContents, homeActive: () => boolean): void {
  const page = new URL(process.env.ELECTRON_RENDERER_URL ?? pathToFileURL(join(__dirname, '../renderer/index.html')).href)
  const read = createWeatherReader()
  contents.ipc.handle(HOME_CHANNELS.homeWeather, (event, ...args) => {
    if (args.length || event.sender !== contents || contents.isDestroyed() || !homeActive()) return null
    const frame = event.senderFrame
    if (!frame || frame !== contents.mainFrame || frame.url !== page.href) return null
    return read()
  })
}
