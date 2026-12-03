import { spawnSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import type { Rect } from './geometry'
import type { OcrEngine, OcrRecognition } from './ocr'

const HELPER_MAX_BUFFER = 64 * 1024 * 1024
const HELPER_TIMEOUT_MS = 30_000

interface HelperChar {
  t: string
  b: [number, number, number, number]
}
interface HelperLine {
  t: string
  c: number
  b: [number, number, number, number]
  chars?: HelperChar[]
}

const toRect = (b: [number, number, number, number]): Rect => ({
  x0: b[0],
  y0: b[1],
  x1: b[2],
  y1: b[3],
})

function createHelperOcrEngine(helperPath: string, languages?: string[]): OcrEngine {
  return (png: Uint8Array): OcrRecognition | null => {
    const args = languages && languages.length > 0 ? [languages.join(',')] : []
    const res = spawnSync(helperPath, args, {
      input: png,
      maxBuffer: HELPER_MAX_BUFFER,
      timeout: HELPER_TIMEOUT_MS,
    })
    if (res.status !== 0 || res.stdout == null) return null
    let parsed: { lines?: HelperLine[]; paper?: number }
    try {

      const text = res.stdout.toString('utf8').replace(/^\uFEFF/, '')
      parsed = JSON.parse(text) as { lines?: HelperLine[]; paper?: number }
    } catch {
      return null
    }
    if (!Array.isArray(parsed.lines)) return null
    return {
      lines: parsed.lines.map((l) => ({
        text: l.t,
        confidence: l.c,
        box: toRect(l.b),
        ...(l.chars ? { chars: l.chars.map((c) => ({ text: c.t, box: toRect(c.b) })) } : {}),
      })),
      ...(typeof parsed.paper === 'number' ? { paperShare: parsed.paper } : {}),
    }
  }
}

/**
 * Build an OcrEngine that shells out to the compiled macOS Vision helper.
 * Returns null when the platform or binary cannot serve (caller converts
 * without OCR — scanned pages keep the bitmap fallback).
 *
 * @param helperPath absolute path to the compiled vision-ocr binary
 * @param languages  optional recognition hints, e.g. ['zh-Hans', 'en-US'];
 *                   omit to let Vision auto-detect
 */
export function createVisionOcrEngine(helperPath: string, languages?: string[]): OcrEngine | null {
  if (process.platform !== 'darwin') return null
  if (!existsSync(helperPath)) return null
  return createHelperOcrEngine(helperPath, languages)
}

/**
 * Build an OcrEngine that shells out to the compiled Windows.Media.Ocr
 * helper (win-ocr.exe). Same null-on-unavailable contract as the Vision
 * engine; machines without any OCR recognizer language make the helper exit
 * non-zero, which the wrapper already maps to "no result" per page.
 *
 * @param helperPath absolute path to the compiled win-ocr.exe
 * @param languages  optional BCP-47 hints tried in order, e.g. ['zh-Hans-CN'];
 *                   omit to use the user-profile languages
 */
export function createWindowsOcrEngine(helperPath: string, languages?: string[]): OcrEngine | null {
  if (process.platform !== 'win32') return null
  if (!existsSync(helperPath)) return null
  return createHelperOcrEngine(helperPath, languages)
}
