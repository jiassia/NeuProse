import type { EmbeddedFont, EmbeddedFontLineMetrics } from '@neuprose/docx-engine'
import { noteEmbeddedFontsChanged, setEmbeddedLineMetrics } from './line-metrics'

let active: FontFace[] = []

function sfntBuffer(data: Uint8Array): ArrayBuffer {
  const whole = data.byteOffset === 0 && data.byteLength === data.buffer.byteLength
  return (whole ? data.buffer : data.slice().buffer) as ArrayBuffer
}

export async function prepareEmbeddedFonts(
  fonts: readonly EmbeddedFont[] | undefined,
): Promise<() => void> {
  if (typeof FontFace === 'undefined' || typeof document === 'undefined') return () => {}
  const loaded = await Promise.all(
    (fonts ?? []).map(async (f) => {
      try {
        const face = new FontFace(f.family, sfntBuffer(f.data), {
          weight: f.bold ? '700' : '400',
          style: f.italic ? 'italic' : 'normal',
        })
        await face.load()
        return face
      } catch {
        return null
      }
    }),
  )
  return () => {
    const revoked = active
    for (const face of revoked) document.fonts.delete(face)
    active = []
    const boxes: Array<{ styled: boolean; family: string } & EmbeddedFontLineMetrics> = []
    loaded.forEach((face, i) => {
      if (!face) return
      document.fonts.add(face)
      active.push(face)
      const f = (fonts ?? [])[i]
      if (f?.lineMetrics)
        boxes.push({ styled: f.bold || f.italic, family: f.family, ...f.lineMetrics })
    })
    setEmbeddedLineMetrics(boxes.sort((a, b) => Number(a.styled) - Number(b.styled)))
    if (revoked.length === 0 && active.length === 0) return
    noteEmbeddedFontsChanged([...revoked, ...active].map((f) => f.family))
    document.fonts.dispatchEvent(new Event('loadingdone'))
  }
}
