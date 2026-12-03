const requested = new Set<string>()

declare global {
  interface Window {

    __neuproseDocFontsSynced?: boolean
  }
}

export async function syncPrivateFonts(): Promise<void> {
  window.__neuproseDocFontsSynced = false
  let faces: Array<{ id: string; family: string; bold: boolean; italic: boolean }>
  try {
    faces = await window.slidesApi.privateFontFaces()
  } catch {
    window.__neuproseDocFontsSynced = true
    return
  }

  if (!Array.isArray(faces)) {
    window.__neuproseDocFontsSynced = true
    return
  }
  const added = await Promise.all(
    faces
      .filter((f) => !requested.has(f.id))
      .map(async (f) => {
        requested.add(f.id)
        try {
          const data = await window.slidesApi.privateFontData(f.id)
          if (!data) return false
          const face = new FontFace(f.family, data, {
            weight: f.bold ? '700' : '400',
            style: f.italic ? 'italic' : 'normal',
          })
          document.fonts.add(face)
          await face.load()
          return true
        } catch {

          return false
        }
      }),
  )

  if (added.some(Boolean)) {
    document.fonts.dispatchEvent(new Event('loadingdone'))

    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)))
  }
  window.__neuproseDocFontsSynced = true
}
