import { useEffect, useId, useRef, useState, type CSSProperties } from 'react'
import { CalendarDays } from 'lucide-react'
import type { HomeWeather } from '../../shared/home-api'
import { useI18n } from './locale'
import { tHome } from './i18n/strings-home-studio'
import { daylight, festival } from './daylight-scene'
import lake from './assets/lake-breeze.gif'
import still from './assets/lake-still.webp?inline'
import './daylight.css'

const weatherLabels = {
  clear: 'skyClear', cloud: 'skyCloud', rain: 'skyRain', snow: 'skySnow', fog: 'skyFog', storm: 'skyStorm',
} as const

function useScene(localWeather: boolean) {
  const scene = useRef<HTMLDivElement>(null)
  const [clock, setClock] = useState(() => new Date())
  const [weather, setWeather] = useState<HomeWeather | null>()
  const [playing, setPlaying] = useState(false)
  useEffect(() => {
    const banner = scene.current
    if (!banner) return
    const reduced = window.matchMedia('(prefers-reduced-motion: reduce)')
    let visible = false
    let disposed = false
    let timer: number | undefined
    let refreshAt = 0
    function update() {
      if (disposed) return
      window.clearTimeout(timer)
      const paused = !visible || document.hidden
      setPlaying(!paused && !reduced.matches)
      if (paused) return
      const date = new Date()
      setClock(date)
      if (localWeather && date.getTime() >= refreshAt) {
        refreshAt = date.getTime() + 30 * 60_000
        window.aiOffice.homeWeather().catch(() => null).then(value => {
          if (!disposed) setWeather(value)
        })
      }
      timer = window.setTimeout(update, 60_000 - date.getTime() % 60_000)
    }
    const observer = new IntersectionObserver(([entry]) => {
      visible = !!entry?.isIntersecting
      update()
    })
    observer.observe(banner)
    document.addEventListener('visibilitychange', update)
    reduced.addEventListener('change', update)
    return () => {
      disposed = true
      window.clearTimeout(timer)
      observer.disconnect()
      document.removeEventListener('visibilitychange', update)
      reduced.removeEventListener('change', update)
    }
  }, [localWeather])
  return { scene, clock, weather, playing }
}

function orbit(progress: number) {
  return `translate(calc(${694 + progress * 244}px + var(--orbit-inset, 0px) * ${1 - progress}), ${107 - 45 * Math.sin(progress * Math.PI)}px)`
}

const lanternPositions = [[650, 94, .63], [705, 69, .8], [957, 65, .58]] as const
const frame = { viewBox: '0 0 1080 255', preserveAspectRatio: 'xMaxYMid slice' }

// Keep the same banner geometry while the saved artwork loads, even without a scene.
export function BannerDate() {
  const { lang } = useI18n()
  const [clock, setClock] = useState(() => new Date())
  useEffect(() => {
    const midnight = new Date(clock)
    midnight.setHours(24, 0, 0, 0)
    const update = () => setClock(new Date())
    const timer = window.setTimeout(update, midnight.getTime() - Date.now())
    return () => window.clearTimeout(timer)
  }, [clock])
  return (
    <time className="daylight-date">
      <CalendarDays size={15} strokeWidth={1.8} aria-hidden="true" />
      {clock.toLocaleDateString(lang, { month: 'long', day: 'numeric' })}
      <span aria-hidden="true">·</span>
      {clock.toLocaleDateString(lang, { weekday: 'long' })}
    </time>
  )
}

export function Daylight({ localWeather }: { localWeather: boolean }) {
  const { lang } = useI18n()
  const id = useId()
  const { scene, clock, weather, playing } = useScene(localWeather)
  const { phase, light, warmth, sun, moon } = daylight(clock.getHours() * 60 + clock.getMinutes(), weather ?? undefined)
  const occasion = festival(clock)
  const autumn = occasion === 'mid-autumn'
  const lanterns = occasion === 'lanterns' || autumn
  const kind = weather?.condition ?? 'clear'
  const wet = kind === 'rain' || kind === 'storm'
  const clouds = kind === 'clear' ? 0 : kind === 'cloud' ? .38 : .82
  const snow = kind === 'snow' || (!localWeather && occasion === 'christmas')
  const sky = {
    '--day': `${light * 100}%`,
    '--twilight': `${warmth * 100}%`,
    '--overcast': `${clouds * 100}%`,
  } as CSSProperties
  return <>
    {localWeather && weather !== undefined && <span className="sky-caption">
      {weather ? `${tHome(lang, weatherLabels[weather.condition])} · ${weather.temperature}°C` : tHome(lang, 'skyFallback')}
    </span>}
    <div ref={scene} className="launch-art daylight" style={sky} aria-hidden="true"
      data-paused={playing ? undefined : ''} data-sky={phase} data-weather={kind} data-festival={occasion}>
      <svg {...frame}>
        <defs>
          <linearGradient id={id + '-air'} x2="0" y2="1">
            <stop className="daylight-zenith" />
            <stop offset=".42" className="daylight-midair" />
            <stop offset=".69" className="daylight-horizon" />
          </linearGradient>
          <radialGradient id={id + '-glow'}>
            <stop stopColor="var(--sunlight)" stopOpacity=".86" />
            <stop offset=".34" stopColor="var(--sunlight)" stopOpacity=".29" />
            <stop offset="1" stopColor="var(--sunlight)" stopOpacity="0" />
          </radialGradient>
          <linearGradient id={id + '-veil'} x1=".25" x2=".31" y1=".12" y2=".93">
            <stop stopColor="var(--aurora)" stopOpacity="0" />
            <stop offset=".66" stopColor="var(--aurora)" stopOpacity=".29" />
            <stop offset="1" stopColor="var(--aurora)" stopOpacity=".78" />
          </linearGradient>
          <linearGradient id={id + '-fade'}>
            <stop stopColor="var(--aurora)" stopOpacity="0" />
            <stop offset=".38" stopColor="var(--aurora)" />
            <stop offset="1" stopColor="var(--aurora)" stopOpacity="0" />
          </linearGradient>
          <mask id={id + '-veil-mask'} style={{ maskType: 'alpha' }}>
            <rect width="1080" height="178" fill={`url(#${id}-fade)`} />
          </mask>
          <path id={id + '-cloud'} d="M0 22Q3 17 34 16Q40 8 60 10C68 -3 96 -4 107 11Q136 10 139 18L177 22Z" />
        </defs>
        <rect width="1080" height="255" fill={`url(#${id}-air)`} />
        {light < 1 && <g opacity={(1 - light) * (1 - clouds)} mask={`url(#${id}-veil-mask)`}>
          <g className="daylight-aurora" fill={`url(#${id}-veil)`}>
            <path d="M150-40H970C751 114 717 46 599 99S391 53 150 150Z" />
            <path opacity=".5" d="M300-35H996C802 146 694 9 512 104S396 69 300 124Z" />
            <path opacity=".38" d="M256-70H854C684 70 567 32 472 70S347 92 256 118Z" />
          </g>
          <path fill="var(--moonlight)" d="m616 44 1 4 4 1-4 1-1 4-1-4-4-1 4-1Zm253 25 1 3 3 1-3 1-1 3-1-3-3-1 3-1Zm-165-42 1 3 3 1-3 1-1 3-1-3-3-1 3-1Z" />
        </g>}
        <path className="daylight-stars" opacity={(1 - light) * (1 - clouds)} d="M385 39h.2m69 39h.3m52-48h.1m23 30h.1m56-36h.2m-22 74h.1 M660 47h1m43 39h.2m88-41h.6m33 48h1m59-44h.2m38 13h.2m-242 41h1m324-73h.2m-36 38h1m-205 11h.2m-21-35h.5" stroke="var(--sunlight)" strokeLinecap="round" strokeWidth="2" />
        <g className="daylight-orb" style={{ transform: orbit(sun) }} opacity={light * (1 - clouds)}>
          <circle r="118" fill={`url(#${id}-glow)`} />
          <circle r="22" fill="var(--sunlight)" />
        </g>
        <g className="daylight-orb" style={{ transform: orbit(moon) }} opacity={(1 - light) * (1 - clouds)}>
          <circle r="68" fill={`url(#${id}-glow)`} opacity=".55" />
          {autumn ? <circle r="26" fill="var(--sunlight)" />
            : <path fill="var(--moonlight)" d="M8-20A21 21 0 1 0 21 9A18 18 0 0 1 8-20" />}
        </g>
        <g className="daylight-clouds" fill="var(--moonlight)" opacity={.14 + light * .42}>
          <use href={'#' + id + '-cloud'} transform="translate(473 56) scale(1.52 .89)" />
          <use href={'#' + id + '-cloud'} transform="translate(904 41) scale(1.45 1.2)" />
          <use href={'#' + id + '-cloud'} transform="translate(726 91) scale(.74 .39)" />
          <use href={'#' + id + '-cloud'} className="daylight-extra" opacity={clouds} transform="translate(540 19) scale(2 2.5)" />
        </g>
      </svg>
      <img className="daylight-lake" src={playing ? lake : still} alt="" draggable={false} />
      <div className="daylight-tint" style={{ maskImage: `url("${still}")` }} />
      <svg {...frame}>
        <g className="daylight-glint" opacity={(1 - clouds) * Math.abs(2 * light - 1) * .68} fill="var(--sunlight)"
          style={{ transform: `translateX(${735 + (light * sun + (1 - light) * moon) * 80}px)` }}>
          <path d="M-12 176h25l-5 1h-18zm-9 4h37l-6 1h-27zm8 4h32l-4 1.5h-25zm-10 6h32l7 1h-42zm17 5h37l-7 1.5h-31zm-31 8h29l-3 1h-24z" />
        </g>
        <g className="daylight-birds" opacity={lanterns ? 0 : light * (1 - clouds)}>
          <path d="M660 82q6-2 10 3 2-6 9-6m10-10q5-1 8 3 1-5 7-5" fill="none" stroke="var(--flight)" strokeLinecap="round" strokeWidth="1.7" />
        </g>
        <g className="daylight-lanterns" data-show={lanterns}>
          {lanternPositions.map(([x, y, size]) => (
            <g key={x} transform={`translate(${x} ${y}) scale(${size})`}>
              <circle r="29" fill={`url(#${id}-glow)`} />
              <rect x="-9" y="-11" width="18" height="21" rx={autumn ? 10 : 5} fill="var(--lantern)" />
              {!autumn && <path d="M-6 -10h12M-6 10h12M0 12v7" stroke="var(--flight)" strokeWidth="1.6" />}
              <ellipse cy="4" rx="5" ry="6" fill="var(--sunlight)" />
              <path d="M-4 10h8M0 10v5" stroke="var(--lantern)" strokeWidth="2" />
            </g>
          ))}
        </g>
        <g data-show={autumn} fill="var(--sunlight)" opacity=".92">
          <path d="M712 180q-5-5-11-4 3 7 11 7t11-7q-6-1-11 4m218 8q-6-5-12-4 3 7 12 7t12-7q-6-1-12 4" />
          <path d="M712 167q-8 9 0 15 8-6 0-15m218 8q-8 9 0 15 8-6 0-15" fill="var(--lantern)" />
        </g>
        <g data-show={occasion === 'new-year'} transform="translate(649 70)" stroke="var(--sunlight)" strokeLinecap="round">
          <g className="daylight-sparks">
            <path strokeWidth="2" d="M0-12v-12M8-8l8-8m-3 16h12M8 8l8 8M0 12v8M-8 8l-8 8M-12 0h-13m17-8-8-8" />
            <path strokeWidth="3" d="M12-28h.1m16 18h.1m-1 19h.1M-12-28h.1M-29-9h.1m2 18h.1" />
          </g>
        </g>
        <path data-show={occasion === 'christmas'} className="daylight-sparks" d="M1066 123h1m-6 16h1m11 8h1m-17 11h1m17 6h1m-42 7h1m-5 15h1m10 5h1" stroke="var(--sunlight)" strokeWidth="4" strokeLinecap="round" />
        <linearGradient id={id + '-mist'} x2="0" y2="1">
          <stop stopColor="var(--moonlight)" stopOpacity="0" />
          <stop offset=".62" stopColor="var(--moonlight)" />
          <stop offset="1" stopColor="var(--moonlight)" stopOpacity="0" />
        </linearGradient>
        <rect className="daylight-extra" y="72" width="1080" height="135" fill={`url(#${id}-mist)`} opacity={kind === 'fog' ? .54 : 0} />
        <pattern id={id + '-drops'} width="73" height="52" patternUnits="userSpaceOnUse">
          <path d="M12 4l-3 7m33 16-4 10" stroke="var(--moonlight)" strokeWidth="1.2" />
        </pattern>
        <pattern id={id + '-flakes'} width="159" height="104" patternUnits="userSpaceOnUse">
          <g fill="var(--moonlight)">
            <circle cx="7" cy="7" r="1.8" /><circle cx="40" cy="28" r="1.3" />
            <circle cx="60" cy="86" r="2.1" /><circle cx="116" cy="13" r="1.5" />
            <circle cx="21" cy="66" r="1" /><circle cx="146" cy="63" r="2" />
            <circle cx="88" cy="48" r="1.2" /><circle cx="107" cy="76" r="1.6" />
          </g>
        </pattern>
        <rect className="daylight-rain" data-show={wet} y="-52" width="1080" height="307" fill={`url(#${id}-drops)`} />
        <rect className="daylight-snow" data-show={snow} y="-104" width="1080" height="359" fill={`url(#${id}-flakes)`} />
      </svg>
    </div>
  </>
}
