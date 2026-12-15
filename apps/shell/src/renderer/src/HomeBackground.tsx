import { useEffect, useRef, useState } from 'react'
import { LaunchArtwork } from './LaunchArtwork'
import { Daylight } from './Daylight'
import { Dropdown, InsetRow } from '@neuprose/ui'
import { imageSize } from '../../../../../packages/cli/src/formats/image-size'
import { tHome } from './i18n/strings-home-studio'
import { useI18n } from './locale'

const database = 'neuprose-home-background'
const limit = 12 * 1024 * 1024
const storedLimit = 2 * 1024 * 1024

// Only the flattened, resized pixels leave this function. Never store a File,
// its original bytes, filename, EXIF, or a filesystem URL.
export async function prepareBackground(file: Blob): Promise<Blob> {
  if (!file.size || file.size > limit) throw new Error('size')
  const bytes = new Uint8Array(await file.arrayBuffer())
  const size = imageSize(bytes)
  if (!size || size.mime === 'image/gif' || file.type !== size.mime ||
      Math.max(size.width, size.height) > 8192 || size.width * size.height > 24_000_000)
    throw new Error('format')
  const bitmap = await createImageBitmap(new Blob([bytes], { type: size.mime }))
  try {
    const scale = Math.min(1, 1920 / Math.max(bitmap.width, bitmap.height))
    const canvas = new OffscreenCanvas(Math.max(1, Math.round(bitmap.width * scale)),
      Math.max(1, Math.round(bitmap.height * scale)))
    const context = canvas.getContext('2d')
    if (!context) throw new Error('canvas')
    context.drawImage(bitmap, 0, 0, canvas.width, canvas.height)
    const result = await canvas.convertToBlob({ type: 'image/webp', quality: 0.82 })
    if (result.type !== 'image/webp' || result.size > storedLimit) throw new Error('size')
    return result
  } finally {
    bitmap.close()
  }
}

// The Home renderer and the separate Settings overlay share an origin.
// Keep binary data out of the synchronous startup settings and IPC.
const modes = ['clock', 'weather', 'waves', 'none', 'custom'] as const
type Mode = typeof modes[number]
type Background = Blob | Exclude<Mode, 'custom'>
function backgroundStore(value?: Background): Promise<Background> {
  return new Promise((resolve, reject) => {
    const open = indexedDB.open(database, 1)
    open.onupgradeneeded = () => open.result.createObjectStore('images')
    open.onerror = () => reject(open.error)
    open.onsuccess = () => {
      const db = open.result
      try {
        const tx = db.transaction('images', value === undefined ? 'readonly' : 'readwrite')
        const store = tx.objectStore('images')
        const read = value === undefined ? store.get('home') : null
        if (value === 'clock') store.delete('home')
        else if (value) store.put(value, 'home')
        tx.onabort = () => reject(tx.error)
        tx.oncomplete = () => {
          const data = read ? read.result : value
          if (data instanceof Blob && data.type === 'image/webp' && data.size <= storedLimit) resolve(data)
          else resolve(data === 'weather' || data === 'waves' || data === 'none' ? data : 'clock')
        }
      } catch (error) {
        reject(error)
      } finally {
        db.close()
      }
    }
  })
}

function useBackground() {
  const [background, setBackground] = useState<Background>()
  useEffect(() => {
    if (typeof indexedDB === 'undefined') return
    let version = 0
    const refresh = async () => {
      const request = ++version
      const value = await backgroundStore().catch(() => 'clock' as const)
      if (request === version) setBackground(value)
    }
    const channel = new BroadcastChannel(database)
    channel.onmessage = refresh
    void refresh()
    return () => {
      ++version
      channel.close()
    }
  }, [])
  return background
}

function BannerImage({ blob }: { blob: Blob }) {
  const ref = useRef<HTMLImageElement>(null)
  useEffect(() => {
    const url = URL.createObjectURL(blob)
    if (ref.current) ref.current.src = url
    return () => URL.revokeObjectURL(url)
  }, [blob])
  return <img ref={ref} className="launch-art home-background" data-testid="home-background"
    alt="" decoding="async" draggable={false} />
}

export function HomeBackground() {
  const value = useBackground()
  if (!value || value === 'none') return null
  if (value === 'waves') return <LaunchArtwork />
  if (value instanceof Blob) return <BannerImage blob={value} />
  return <Daylight key={value} localWeather={value === 'weather'} />
}

const modeLabels = {
  clock: 'skyClock', weather: 'skyWeather', waves: 'skyWaves', none: 'skyNone', custom: 'skyCustom',
} as const

export function HomeBackgroundSetting() {
  const { lang } = useI18n()
  const input = useRef<HTMLInputElement>(null)
  const background = useBackground()
  const current = background instanceof Blob ? 'custom' : background ?? 'clock'
  const [state, setState] = useState<'busy' | 'backgroundError'>()
  const busy = state === 'busy'
  async function save(value: File | Exclude<Mode, 'custom'>) {
    setState('busy')
    try {
      await backgroundStore(value instanceof File ? await prepareBackground(value) : value)
      const channel = new BroadcastChannel(database)
      channel.postMessage('changed')
      channel.close()
      setState(undefined)
    } catch {
      setState('backgroundError')
    }
  }
  return <InsetRow className="set-field" label={tHome(lang, 'backgroundTitle')}
    description={<span role="status">{tHome(lang, state === 'backgroundError' ? state : 'backgroundHint')}</span>}
    control={<div className="set-btn-row" data-testid="home-background-mode" aria-busy={busy}>
      <input hidden ref={input} type="file" accept="image/jpeg,image/png" data-testid="home-background-file"
        onChange={event => {
          const file = event.target.files?.[0]
          event.target.value = ''
          if (file) void save(file)
        }} />
      <Dropdown className="set-dd" ariaLabel={tHome(lang, 'backgroundTitle')} value={current}
        disabled={busy || !background}
        options={modes.map(value => ({ value, label: tHome(lang, modeLabels[value]) }))}
        onPick={value => {
          const mode = modes.find(item => item === value)
          if (mode === 'custom') input.current?.click()
          else if (mode) void save(mode)
        }} />
      {current === 'custom' && <button type="button" className="as-v2-btn as-v2-btn--sm set-btn" disabled={busy}
        data-testid="home-background-pick" onClick={() => input.current?.click()}>
        {tHome(lang, 'backgroundPick')}
      </button>}
    </div>} />
}
