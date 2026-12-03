import { decompressionStream, streamBytes } from '@neuprose/zip-gate'
import { convertEmfToDataUrl, convertWmfToDataUrl } from './vendor/emf-converter/index.mjs'
import { decodeSymbolText } from './symbol-fonts'

const EMF_MIMES = new Set(['image/emf', 'image/x-emf'])

const FONT_FAMILY_MAP = {
  游ゴシック: 'Yu Gothic',
  游明朝: 'Yu Mincho',
  メイリオ: 'Meiryo',
  'ｍｓ ｐゴシック': 'MS PGothic',
  'ｍｓ ゴシック': 'MS Gothic',
  'ｍｓ ｕｉゴシック': 'MS UI Gothic',
  'ｍｓ ｐ明朝': 'MS PMincho',
  'ｍｓ 明朝': 'MS Mincho',
}
const WMF_MIMES = new Set(['image/wmf', 'image/x-wmf'])

const EMZ_MIMES = new Set(['image/emz', 'image/x-emz'])
const WMZ_MIMES = new Set(['image/wmz', 'image/x-wmz'])

export function isMetafileMime(mime: string | undefined): mime is string {
  return (
    mime !== undefined &&
    (EMF_MIMES.has(mime) || WMF_MIMES.has(mime) || EMZ_MIMES.has(mime) || WMZ_MIMES.has(mime))
  )
}

function isGzip(bytes: Uint8Array): boolean {
  return bytes.length > 2 && bytes[0] === 0x1f && bytes[1] === 0x8b
}

export const MAX_METAFILE_GUNZIP_BYTES = 64 * 1024 * 1024

async function gunzip(bytes: Uint8Array): Promise<Uint8Array> {

  const reader = streamBytes(bytes).pipeThrough(decompressionStream('gzip')).getReader()
  const chunks: Uint8Array[] = []
  let total = 0
  for (;;) {
    const { done, value } = await reader.read()
    if (done) break
    total += value.byteLength
    if (total > MAX_METAFILE_GUNZIP_BYTES) {
      await reader.cancel()
      throw new Error(
        `metafile gunzip output exceeds ${MAX_METAFILE_GUNZIP_BYTES} bytes (possible zip bomb)`,
      )
    }
    chunks.push(value)
  }
  const out = new Uint8Array(total)
  let off = 0
  for (const chunk of chunks) {
    out.set(chunk, off)
    off += chunk.byteLength
  }
  return out
}

function looksLikeEmf(bytes: Uint8Array): boolean {
  if (bytes.length < 44) return false
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return dv.getUint32(0, true) === 1 && dv.getUint32(40, true) === 0x464d4520
}

function looksLikeWmf(bytes: Uint8Array): boolean {
  if (bytes.length < 18) return false
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (dv.getUint32(0, true) === 0x9ac6cdd7) return true
  const type = dv.getUint16(0, true)
  return (type === 1 || type === 2) && dv.getUint16(2, true) === 9
}

export interface MetafileRasterOptions {

  maxSidePx?: number
}

export async function metafileToDataUrl(
  bytes: ArrayBuffer | Uint8Array,
  mime: string,
  raster: MetafileRasterOptions = {},
): Promise<string | null> {
  try {
    let u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)
    if (isGzip(u8)) u8 = await gunzip(u8)
    const buffer = u8.slice().buffer
    if (!isMetafileMime(mime)) return null

    let isEmf: boolean
    if (looksLikeEmf(u8)) isEmf = true
    else if (looksLikeWmf(u8)) isEmf = false
    else isEmf = EMF_MIMES.has(mime) || EMZ_MIMES.has(mime)
    const opts = {
      dpiScale: 2,
      fontFamilyMap: FONT_FAMILY_MAP,
      symbolTextMap: decodeSymbolText,
      ...(raster.maxSidePx ? { maxWidth: raster.maxSidePx, maxHeight: raster.maxSidePx } : {}),
    }
    const result = isEmf
      ? await convertEmfToDataUrl(buffer, opts)
      : await convertWmfToDataUrl(buffer, opts)
    if (result === null) {
      console.warn(`metafileToDataUrl: converter returned null (${mime}, ${u8.byteLength} bytes)`)
    }
    return result
  } catch (err) {
    console.warn(`metafileToDataUrl: conversion failed (${mime}):`, err)
    return null
  }
}
