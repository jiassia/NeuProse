import { existsSync, readFileSync } from 'node:fs'

import createHarfBuzz from '../../../../node_modules/harfbuzzjs/dist/harfbuzz.js'
import hbWasmPath from '../../../../node_modules/harfbuzzjs/dist/harfbuzz.wasm?asset'

type Script = 'arabic' | 'hebrew' | 'thai' | 'devanagari'

const SCRIPT_RES: Array<[Script, RegExp]> = [
  ['arabic', /[\u0600-\u06ff\u0750-\u077f\u08a0-\u08ff\ufb50-\ufdff\ufe70-\ufeff]/],
  ['hebrew', /[\u0590-\u05ff\ufb1d-\ufb4f]/],
  ['thai', /[\u0e00-\u0e7f]/],
  ['devanagari', /[\u0900-\u097f]/],
]

export function complexScriptOf(text: string): Script | null {
  for (const [script, re] of SCRIPT_RES) {
    if (re.test(text)) return script
  }
  return null
}

const FONT_TABLE: Record<
  string,
  Array<{ script: Script; file: string; family: string; sample: string }>
> = {
  darwin: [
    {
      script: 'arabic',
      file: '/System/Library/Fonts/GeezaPro.ttc',
      family: 'Geeza Pro',
      sample: 'ا',
    },
    {
      script: 'hebrew',
      file: '/System/Library/Fonts/Supplemental/Tahoma.ttf',
      family: 'Tahoma',
      sample: 'א',
    },
    {
      script: 'thai',
      file: '/System/Library/Fonts/Supplemental/Thonburi.ttc',
      family: 'Thonburi',
      sample: 'ก',
    },
    {
      script: 'devanagari',
      file: '/System/Library/Fonts/Supplemental/DevanagariMT.ttc',
      family: 'Devanagari MT',
      sample: 'क',
    },
  ],
  win32: [
    { script: 'arabic', file: 'C:\\Windows\\Fonts\\tahoma.ttf', family: 'Tahoma', sample: 'ا' },
    { script: 'hebrew', file: 'C:\\Windows\\Fonts\\tahoma.ttf', family: 'Tahoma', sample: 'א' },
    {
      script: 'thai',
      file: 'C:\\Windows\\Fonts\\leelawui.ttf',
      family: 'Leelawadee UI',
      sample: 'ก',
    },
    {
      script: 'devanagari',
      file: 'C:\\Windows\\Fonts\\Nirmala.ttf',
      family: 'Nirmala UI',
      sample: 'क',
    },
  ],
}

interface HbModule {
  wasmExports: Record<string, (...args: number[]) => number>
  HEAPU8: Uint8Array
  HEAPU16: Uint16Array
  HEAP32: Int32Array
  HEAPU32: Uint32Array
}

interface LoadedFont {
  fontPtr: number
  upem: number
  family: string
}

let hb: HbModule | null = null
const fonts = new Map<Script, LoadedFont>()

const SCRIPT_SAMPLES: Record<Script, string> = {
  arabic: 'ا',
  hebrew: 'א',
  thai: 'ก',
  devanagari: 'क',
}

export interface ShapedPrefFace {
  family: string
  bytes: () => ArrayBuffer | null
}

const prefFonts = new Map<string, LoadedFont | null>()

function loadHbFont(bytes: Uint8Array, family: string): LoadedFont | null {
  if (!hb) return null
  const ex = hb.wasmExports
  const ptr = ex.malloc!(bytes.length)
  hb.HEAPU8.set(bytes, ptr)
  const blob = ex.hb_blob_create!(ptr, bytes.length, 2, 0, 0)
  const face = ex.hb_face_create!(blob, 0)
  const upem = ex.hb_face_get_upem!(face)
  if (!upem) return null
  return { fontPtr: ex.hb_font_create!(face), upem, family }
}

function loadPrefFont(script: Script, pref: ShapedPrefFace, styleKey: string): LoadedFont | null {

  if (!hb) return null

  const key = `${script}|${pref.family}|${styleKey}`
  const hit = prefFonts.get(key)
  if (hit !== undefined) return hit
  let loaded: LoadedFont | null = null
  try {
    const ab = pref.bytes()
    if (ab) {
      const cand = loadHbFont(new Uint8Array(ab), pref.family)

      if (cand && shapeUnits(cand, SCRIPT_SAMPLES[script], true) != null) loaded = cand
    }
  } catch {

  }
  prefFonts.set(key, loaded)
  return loaded
}

const unitsCache = new Map<string, number>()

const gtCache = new Map<string, number>()
const gtPending = new Set<string>()
const gtKey = (text: string, family: string, bold: boolean, italic: boolean) =>
  `${bold ? 'b' : ''}${italic ? 'i' : ''}|${family}|${text}`
let started = false
let readyPromise: Promise<void> = Promise.resolve()

export function shapedMetricsReady(): Promise<void> {
  initShapedMetrics()

  return Promise.race([readyPromise, new Promise<void>((r) => setTimeout(r, 3000))])
}

export function initShapedMetrics(): void {
  if (started) return
  started = true
  readyPromise = (async () => {
    try {
      const wasmBinary = readFileSync(hbWasmPath)

      const factory = createHarfBuzz as unknown as (
        arg?: Record<string, unknown>,
      ) => Promise<unknown>
      const mod = (await factory({ wasmBinary })) as HbModule
      const ex = mod.wasmExports
      for (const entry of FONT_TABLE[process.platform] ?? []) {
        if (fonts.has(entry.script) || !existsSync(entry.file)) continue
        try {
          const bytes = readFileSync(entry.file)
          const ptr = ex.malloc!(bytes.length)
          mod.HEAPU8.set(bytes, ptr)

          const blob = ex.hb_blob_create!(ptr, bytes.length, 2, 0, 0)
          const face = ex.hb_face_create!(blob, 0)
          const upem = ex.hb_face_get_upem!(face)
          const fontPtr = ex.hb_font_create!(face)
          const loaded: LoadedFont = { fontPtr, upem, family: entry.family }

          hb = mod
          if (shapeUnits(loaded, entry.sample, true) != null) fonts.set(entry.script, loaded)
        } catch {

        }
      }
      hb = mod
    } catch {
      hb = null
    }
  })()
}

function shapeUnits(font: LoadedFont, text: string, checkCoverage = false): number | null {
  if (!hb) return null
  const ex = hb.wasmExports
  const buf = ex.hb_buffer_create!()
  try {
    const strPtr = ex.malloc!(text.length * 2)
    for (let i = 0; i < text.length; i++) hb.HEAPU16[strPtr / 2 + i] = text.charCodeAt(i)
    ex.hb_buffer_add_utf16!(buf, strPtr, text.length, 0, text.length)
    ex.free!(strPtr)
    ex.hb_buffer_guess_segment_properties!(buf)
    ex.hb_shape!(font.fontPtr, buf, 0, 0)
    const n = ex.hb_buffer_get_length!(buf)
    if (checkCoverage) {
      const infoPtr = ex.hb_buffer_get_glyph_infos!(buf, 0) / 4
      for (let i = 0; i < n; i++) {
        if (hb.HEAPU32[infoPtr + i * 5] === 0) return null
      }
    }
    const posPtr = ex.hb_buffer_get_glyph_positions!(buf, 0) / 4
    let units = 0
    for (let i = 0; i < n; i++) units += hb.HEAP32[posPtr + i * 5]!
    return units
  } finally {
    ex.hb_buffer_destroy!(buf)
  }
}

export function shapedMeasure(
  text: string,
  fontSizePx: number,
  bold = false,
  italic = false,
  pref?: ShapedPrefFace,
): number | null {
  const script = complexScriptOf(text)
  if (!script) return null
  const styleKey = `${bold ? 'b' : ''}${italic ? 'i' : ''}`
  const font = (pref ? loadPrefFont(script, pref, styleKey) : null) ?? fonts.get(script)
  if (!font) return null
  const key = gtKey(text, font.family, bold, italic)
  const gt = gtCache.get(key)
  if (gt != null) return (gt / 100) * fontSizePx
  gtPending.add(key)
  const unitsKey = `${font.family}|${styleKey}|${text}`
  let units = unitsCache.get(unitsKey)
  if (units == null) {
    const u = shapeUnits(font, text)
    if (u == null) return null
    unitsCache.set(unitsKey, u)
    units = u
  }
  return (units / font.upem) * fontSizePx
}

export async function refineComplexWidths(wc: {
  executeJavaScript(code: string): Promise<unknown>
}): Promise<boolean> {
  if (!gtPending.size) return false
  const items = [...gtPending]
  gtPending.clear()
  const payload = items.map((key) => {
    const [flags = '', family = '', ...rest] = key.split('|')
    return {
      key,
      family,
      text: rest.join('|'),
      bold: flags.includes('b'),
      italic: flags.includes('i'),
    }
  })
  try {
    const widths = (await wc.executeJavaScript(`(async () => {
      const items = ${JSON.stringify(payload)}
      // Ground truth requires the REAL faces: layout may resolve to Office-private
      // fonts Chromium cannot see by name, and this refinement can run before
      // doc-fonts syncs them — measuring the fallback would bake wrong widths in
      const need = new Set(items.map((it) => it.family))
      let privateFams = new Set()
      try {
        const faces = await window.slidesApi.privateFontFaces()
        privateFams = new Set((Array.isArray(faces) ? faces : []).map((f) => f.family))
        for (const f of Array.isArray(faces) ? faces : []) {
          if (!need.has(f.family)) continue
          // Each face registers independently: one bad face must not skip the rest
          try {
            const weight = f.bold ? '700' : '400'
            const style = f.italic ? 'italic' : 'normal'
            let have = false
            document.fonts.forEach((x) => {
              if (x.family === f.family && x.weight === weight && x.style === style) have = true
            })
            if (have) continue
            const data = await window.slidesApi.privateFontData(f.id)
            if (!data) continue
            const face = new FontFace(f.family, data, { weight, style })
            document.fonts.add(face)
            await face.load()
          } catch { /* this face keeps the fallback; check() below skips it */ }
        }
      } catch { /* no private-face listing: system fonts still pass check() */ }
      // fonts.check() returns true for unknown families on modern Chromium
      // (fallback counts as renderable), so it cannot gate this. A family is
      // measurable when it is NOT a private face (main resolved it to a system
      // font Chromium sees by name) or any face of it is registered — missing
      // styles are synthesized identically by canvas drawing and measureText.
      const registered = new Set()
      document.fonts.forEach((x) => registered.add(x.family))
      const ctx = document.createElement('canvas').getContext('2d')
      // The renderer's own drawing stack (konva-adapter displayFontFamily): glyphs the face
      // lacks fall back per family (Korean-named faces to Malgun/Apple SD Gothic Neo, …), and
      // measuring them in any other fallback font would shift every following glyph
      const stackOf = typeof window.__neuproseDisplayFontFamily === 'function'
        ? window.__neuproseDisplayFontFamily
        : (f) => '"' + f + '", \\'PingFang SC\\', \\'Microsoft YaHei\\', \\'Yu Gothic\\', \\'Malgun Gothic\\', sans-serif'
      const out = {}
      for (const it of items) {
        if (privateFams.has(it.family) && !registered.has(it.family)) {
          out[it.key] = null // family not available yet — stays pending
          continue
        }
        ctx.font = (it.italic ? 'italic ' : '') + (it.bold ? 'bold ' : '') +
          '100px ' + stackOf(it.family)
        out[it.key] = ctx.measureText(it.text).width
      }
      return out
    })()`)) as Record<string, number>
    let added = false
    for (const [k, w] of Object.entries(widths)) {
      if (typeof w === 'number' && Number.isFinite(w)) {
        gtCache.set(k, w)
        added = true
      } else {
        gtPending.add(k)
      }
    }
    return added
  } catch {
    for (const it of items) gtPending.add(it)
    return false
  }
}

export function gtMeasure(
  text: string,
  family: string,
  fontSizePx: number,
  bold = false,
  italic = false,
): number | null {
  const key = gtKey(text, family, bold, italic)
  const gt = gtCache.get(key)
  if (gt != null) return (gt / 100) * fontSizePx
  gtPending.add(key)
  return null
}

export function shapedFamily(
  text: string,
  pref?: ShapedPrefFace,
  bold = false,
  italic = false,
): string | null {
  const script = complexScriptOf(text)
  if (!script) return null
  if (pref) {
    const f = loadPrefFont(script, pref, `${bold ? 'b' : ''}${italic ? 'i' : ''}`)
    if (f) return f.family
  }
  return fonts.get(script)?.family ?? null
}
