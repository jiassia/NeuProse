const CONTAINER_BOXES = new Set(['moov', 'trak', 'mdia', 'minf', 'stbl'])

/**
 * Audio codecs Chromium's mp4 demuxer knows but cannot decode (no license/support):
 * Dolby AC-3/E-AC-3, DTS family, Apple Lossless, Dolby TrueHD, AMR. AAC (mp4a),
 * MP3, Opus, FLAC and the PCM variants all play fine.
 */
const CHROMIUM_UNPLAYABLE_AUDIO = new Set([
  'ac-3',
  'ec-3',
  'ac-4',
  'dtsc',
  'dtse',
  'dtsh',
  'dtsl',
  'dtsx',
  'alac',
  'mlpa',
  'samr',
  'sawb',
])

function fourcc(bytes: Uint8Array, off: number): string {
  return String.fromCharCode(bytes[off]!, bytes[off + 1]!, bytes[off + 2]!, bytes[off + 3]!)
}

function readU32(bytes: Uint8Array, off: number): number {
  return (
    ((bytes[off]! << 24) | (bytes[off + 1]! << 16) | (bytes[off + 2]! << 8) | bytes[off + 3]!) >>> 0
  )
}

interface TrackState {
  handler?: string
  formats: string[]
  size?: { width: number; height: number }
}

function readTkhd(bytes: Uint8Array, payload: number, end: number): TrackState['size'] {
  const version = bytes[payload]!
  const widthOff = payload + (version === 1 ? 88 : 76)
  if (widthOff + 8 > end) return undefined
  const width = readU32(bytes, widthOff) / 65536
  const height = readU32(bytes, widthOff + 4) / 65536
  if (!(width > 0 && height > 0)) return undefined
  const m = widthOff - 36
  const a = readU32(bytes, m)
  const b = readU32(bytes, m + 4)
  const c = readU32(bytes, m + 12)
  const d = readU32(bytes, m + 16)
  const rotated = a === 0 && d === 0 && b !== 0 && c !== 0
  return rotated ? { width: height, height: width } : { width, height }
}

function walk(
  bytes: Uint8Array,
  start: number,
  end: number,
  track: TrackState | null,
  out: TrackState[],
  parent = '',
): void {
  let off = start
  while (off + 8 <= end) {
    let size = readU32(bytes, off)
    const type = fourcc(bytes, off + 4)
    let payload = off + 8
    if (size === 1) {
      if (off + 16 > end) return

      if (readU32(bytes, off + 8) !== 0) return
      size = readU32(bytes, off + 12)
      payload = off + 16
    } else if (size === 0) {
      size = end - off
    }
    if (size < 8 || off + size > end) return
    const boxEnd = off + size

    if (type === 'trak') {
      const t: TrackState = { formats: [] }
      walk(bytes, payload, boxEnd, t, out)
      out.push(t)
    } else if (CONTAINER_BOXES.has(type)) {
      walk(bytes, payload, boxEnd, track, out, type)
    } else if (type === 'tkhd' && track) {
      track.size = readTkhd(bytes, payload, boxEnd)
    } else if (type === 'hdlr' && track && parent === 'mdia') {

      if (payload + 12 <= boxEnd) track.handler = fourcc(bytes, payload + 8)
    } else if (type === 'stsd' && track) {

      let p = payload + 8
      const count = payload + 8 <= boxEnd ? readU32(bytes, payload + 4) : 0
      for (let i = 0; i < count && p + 8 <= boxEnd; i++) {
        const esize = readU32(bytes, p)
        if (esize < 8 || p + esize > boxEnd) break
        track.formats.push(fourcc(bytes, p + 4))
        p += esize
      }
    }
    off = boxEnd
  }
}

export function audioSampleFormats(bytes: Uint8Array): string[] {
  return tracks(bytes)
    .filter((t) => t.handler === 'soun')
    .flatMap((t) => t.formats)
}

function tracks(bytes: Uint8Array): TrackState[] {
  const out: TrackState[] = []
  walk(bytes, 0, bytes.length, null, out)
  return out
}

export function mp4VideoSize(bytes: Uint8Array): { width: number; height: number } | null {
  return tracks(bytes).find((t) => t.handler === 'vide' && t.size)?.size ?? null
}

export function unplayableAudioCodec(bytes: Uint8Array): string | null {
  for (const f of audioSampleFormats(bytes)) {
    const norm = f.trim().toLowerCase()
    if (CHROMIUM_UNPLAYABLE_AUDIO.has(norm)) return norm
  }
  return null
}
