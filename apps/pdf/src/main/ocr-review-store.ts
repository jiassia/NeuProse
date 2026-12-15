import { createHash, randomUUID } from 'node:crypto'
import { closeSync, existsSync, fsyncSync, mkdirSync, openSync, readFileSync, renameSync, statSync, unlinkSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import type { PdfOcrReview, PdfReviewedRegion } from '../shared/ipc'

const MAX_BYTES = 4 * 1024 * 1024
const digest = (value: string) => createHash('sha256').update(value).digest('hex')
const regionId = /^[a-z0-9-]{1,80}$/
const validRect = (r: unknown): r is PdfReviewedRegion['rect'] => Array.isArray(r) && r.length === 4 &&
  r.every(value => typeof value === 'number' && Number.isFinite(value) && Math.abs(value) <= 1_000_000) && r[0] < r[2] && r[1] < r[3]
function validRegion(value: unknown): value is PdfReviewedRegion {
  if (!value || typeof value !== 'object') return false
  const { id, page, rect, label, text, recognition, feedback } = value as PdfReviewedRegion
  if (feedback !== undefined && (!feedback || typeof feedback.unreadable !== 'boolean' ||
      typeof feedback.target !== 'string' || feedback.target.length > 2048 ||
      !['pending', 'modified', 'responded', 'retained'].includes(feedback.status))) return false
  if (label !== undefined && (typeof label !== 'string' || !label.trim() || label.length > 128 || /[\r\n]/.test(label))) return false
  if (typeof id !== 'string' || !regionId.test(id) || !Number.isSafeInteger(page) || page < 1 || page > 999999 ||
      !validRect(rect) || typeof text !== 'string' || text.length > 4000 ||
      (feedback?.unreadable ? text !== '' : !text.trim() && label === undefined)) return false
  if (recognition === undefined) return true
  return !!recognition && ['recognized', 'empty', 'unavailable'].includes(recognition.status) && Array.isArray(recognition.lines) &&
    recognition.lines.length <= 100 && recognition.lines.every(line => line && typeof line.text === 'string' && line.text.length <= 400 &&
      typeof line.uncertain === 'boolean' && validRect(line.rect))
}

function location(userData: string, path: string, sourceSha256: string) {
  if (!/^[0-9a-f]{64}$/.test(sourceSha256)) throw new Error('Invalid PDF version')
  const canonical = resolve(path)
  const dir = join(userData, 'pdf-reading-corrections', digest(process.platform === 'win32' ? canonical.toLowerCase() : canonical))
  return { dir, file: join(dir, sourceSha256 + '.json') }
}

/** Corrections apply only to the exact PDF bytes, in their original one-based page order. */
export function readPdfOcrReviews(userData: string, path: string, sourceSha256: string): PdfOcrReview {
  const { dir, file } = location(userData, path, sourceSha256)
  if (!existsSync(file)) return { status: existsSync(dir) ? 'stale' : 'none', pages: {}, revision: '' }
  if (statSync(file).size > MAX_BYTES) throw new Error('PDF reading notes exceed the storage limit')
  const bytes = readFileSync(file, 'utf8')
  const raw = JSON.parse(bytes)
  const current = raw?.format === 2
  const pages = current ? raw.pages : raw
  const regions = current ? raw.regions : []
  if (!pages || typeof pages !== 'object' || Array.isArray(pages) ||
      Object.entries(pages).some(([page, text]) => !/^[1-9]\d{0,5}$/.test(page) || typeof text !== 'string'))
    throw new Error('Invalid PDF reading notes')
  if (!Array.isArray(regions) || regions.length > 100 || regions.some(item => !validRegion(item)) || new Set(regions.map(item => item.id)).size !== regions.length)
    throw new Error('Invalid PDF region reviews')
  return { status: Object.keys(pages).length || regions.length ? 'confirmed' : 'none', pages, revision: digest(bytes),
    ...(regions.length ? { regions } : {}) }
}

export function writePdfOcrReview(userData: string, path: string, sha: string, page: number, text: string | null, expectedRevision: string): PdfOcrReview {
  if (!Number.isSafeInteger(page) || page < 1 || page > 999999 ||
      (text !== null && (typeof text !== 'string' || !text.trim() || text.length > 100000)))
    throw new Error('Invalid PDF page correction')
  return writeReview(userData, path, sha, expectedRevision, current => {
    const pages = { ...current.pages }
    if (text === null) delete pages[page]
    else pages[page] = text
    return { pages, regions: current.regions ?? [] }
  })
}

export function writePdfRegionReview(userData: string, path: string, sha: string, id: string, region: PdfReviewedRegion | null, expectedRevision: string) {
  if (typeof id !== 'string' || !regionId.test(id) || (region !== null && (!validRegion(region) || region.id !== id)))
    throw new Error('Invalid PDF region correction')
  return writeReview(userData, path, sha, expectedRevision, current => {
    const regions = [...(current.regions ?? [])]
    const index = regions.findIndex(item => item.id === id)
    if (index >= 0) regions.splice(index, 1, ...(region ? [region] : []))
    else if (region) regions.push(region)
    if (regions.length > 100) throw new Error('PDF region review limit reached')
    return { pages: current.pages, regions }
  })
}

function writeReview(userData: string, path: string, sha: string, expectedRevision: string,
  update: (current: PdfOcrReview) => { pages: PdfOcrReview['pages']; regions: PdfReviewedRegion[] }): PdfOcrReview {
  const { dir, file } = location(userData, path, sha)
  mkdirSync(dir, { recursive: true })
  const lock = file + '.lock'
  let fd: number
  try { fd = openSync(lock, 'wx', 0o600) } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
    const owner = Number(readFileSync(lock, 'utf8'))
    if (!Number.isSafeInteger(owner) || owner <= 0) throw new Error('PDF reading notes are busy', { cause: error })
    try { process.kill(owner, 0) } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'ESRCH') unlinkSync(lock)
    }
    fd = openSync(lock, 'wx', 0o600)
  }
  const temp = file + '.' + randomUUID() + '.tmp'
  try {
    writeFileSync(fd, String(process.pid))
    const current = readPdfOcrReviews(userData, path, sha)
    if (current.revision !== expectedRevision) throw new Error('REVISION_CONFLICT')
    const { pages, regions } = update(current)
    const serialized = JSON.stringify(regions.length ? { format: 2, pages, regions } : pages)
    if (Buffer.byteLength(serialized) > MAX_BYTES) throw new Error('PDF reading notes exceed the storage limit')
    const out = openSync(temp, 'wx', 0o600)
    try { writeFileSync(out, serialized); fsyncSync(out) } finally { closeSync(out) }
    renameSync(temp, file)
    return readPdfOcrReviews(userData, path, sha)
  } finally {
    closeSync(fd)
    if (existsSync(temp)) unlinkSync(temp)
    unlinkSync(lock)
  }
}
