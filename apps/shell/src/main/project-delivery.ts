import { createHash } from 'node:crypto'
import { extname } from 'node:path'
import JSZip from 'jszip'
import { parseDocx } from '@neuprose/docx-engine'
import { openPptx } from '@neuprose/pptx-engine'
import { readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { PDFDocument } from 'pdf-lib'
import { PNG } from 'pngjs'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

const selection = {
  type: 'object', additionalProperties: false, required: ['path'], properties: {
    path: { type: 'string', minLength: 1, maxLength: 4096 },
    version: { type: 'string', pattern: '^disk:[a-f0-9]{64}$' },
  },
}
export const deliverySchema = {
  type: 'object', additionalProperties: false, required: ['mode', 'files'], properties: {
    mode: { type: 'string', enum: ['preview', 'create'] },
    output: { type: 'string', minLength: 1, maxLength: 4096 },
    files: { type: 'array', minItems: 1, maxItems: 50, items: selection },
    references: { type: 'array', maxItems: 50, items: {
      ...selection, properties: {
        ...selection.properties, page: { type: 'integer', minimum: 1 },
      },
    } },
    requireResolvedWordComments: { type: 'boolean' },
  },
}

const manifestName = 'MANIFEST.json'
const maxReadBytes = 100 * 1024 * 1024
const versionOf = (bytes: Buffer) => 'disk:' + createHash('sha256').update(bytes).digest('hex')
type Selection = { path: string; version?: string; page?: number }
type LoadedFile = { path: string; bytes: Buffer }
type Inspection = { format: string; pages?: number; sheets?: string[]; slides?: number; pendingWordThreads?: number; vbaProject?: boolean; charts?: number; externalLinks?: number; width?: number; height?: number }
type Entry = Inspection & { path: string; version: string; bytes: number; page?: number }
type Issue = { path: string; check: string; message: string }

function invalid(message: string): never { throw new RuntimeError('INVALID_ARGUMENT', message) }

function selectedFiles(value: unknown, reference: boolean, requireVersion: boolean): Selection[] {
  if (!Array.isArray(value) || (!reference && !value.length) || value.length > 50) invalid('Select between 1 and 50 deliverables and up to 50 references.')
  return value.map(item => {
    if (!item || typeof item.path !== 'string' || !item.path.trim() || item.path.length > 4096) invalid('Select a workspace-relative file path.')
    const path = item.path.replaceAll('\\', '/')
    // The archive must extract to the same tree on every supported platform.
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    if (path.split('/').some((part: string) => !part || part.startsWith('.') || /[<>:"|?*\x00-\x1f]/.test(part) || /[. ]$/.test(part) || /^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)/i.test(part)))
      invalid('Unsupported delivery path: ' + path)
    if (requireVersion || item.version !== undefined) {
      if (typeof item.version !== 'string' || !/^disk:[a-f0-9]{64}$/.test(item.version))
        invalid('Supply the saved file version returned by preview for ' + path)
    }
    if (item.page !== undefined && (!reference || !Number.isSafeInteger(item.page) || item.page < 1)) invalid('Specify a positive PDF reference page.')
    return { path, version: item.version, page: item.page }
  })
}

async function inspect(path: string, bytes: Buffer): Promise<Inspection> {
  if (!bytes.length) throw new Error('The selected file is empty.')
  const format = extname(path).toLowerCase().slice(1)
  switch (format) {
    case 'docx': {
      const doc = await parseDocx(bytes)
      return { format, pendingWordThreads: doc.comments.filter(comment => !comment.parentId && !comment.done).length }
    }
    case 'xlsm': case 'xlsx': {
      const book = await readBasicWorkbook(bytes)
      const archive = await JSZip.loadAsync(bytes)
      const workbook = await archive.file('xl/workbook.xml')?.async('string')
      const declared = workbook?.match(/<sheet\b[^>]*\bsheetId=/g)?.length
      if (!declared || book.snapshot.sheets.length !== declared) throw new Error('One or more worksheets could not be reopened.')
      const parts = Object.keys(archive.files)
      return { format, sheets: book.snapshot.sheets.map(sheet => sheet.name), vbaProject: !!archive.file('xl/vbaProject.bin'),
        charts: parts.filter(name => /^xl\/charts\/[^/]+\.xml$/i.test(name)).length,
        externalLinks: parts.filter(name => /^xl\/externalLinks\/[^/]+\.xml$/i.test(name)).length }
    }
    case 'pptx': {
      const parsed = await openPptx(bytes)
      if (!parsed.deck.slides.length || parsed.deck.slides.length !== parsed.archive.readPresentation().slidePaths.length)
        throw new Error('One or more slides could not be reopened.')
      return { format, slides: parsed.deck.slides.length }
    }
    case 'pdf': {
      const pages = (await PDFDocument.load(bytes, { updateMetadata: false, throwOnInvalidObject: true })).getPageCount()
      if (pages < 1) throw new Error('PDF has no readable pages.')
      return { format, pages }
    }
    case 'png': {
      if (bytes.length < 24 || bytes.readUInt32BE(16) * bytes.readUInt32BE(20) > 16_000_000) throw new Error('Select a PNG up to 16 megapixels.')
      const image = PNG.sync.read(bytes, { checkCRC: true })
      return { format, width: image.width, height: image.height }
    }
    case 'md': case 'markdown': case 'txt': case 'tex': case 'bib': case 'csv': case 'tsv': {
      const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
      if (text.includes('\0')) throw new Error('The file contains binary data.')
      return { format }
    }
    default: throw new Error('Delivery inspection does not support this file format.')
  }
}

export async function prepareProjectDelivery(
  input: Record<string, unknown>,
  read: (path: string) => Promise<LoadedFile>,
  signal: AbortSignal,
) {
  if (input.mode !== 'preview' && input.mode !== 'create') invalid('Specify preview or create.')
  const create = input.mode === 'create'
  if (create && (typeof input.output !== 'string' || !/\.zip$/i.test(input.output))) invalid('Specify a new ZIP output filename.')
  if (input.requireResolvedWordComments !== undefined && typeof input.requireResolvedWordComments !== 'boolean')
    invalid('requireResolvedWordComments must be a boolean.')
  const files = selectedFiles(input.files, false, create)
  const references = selectedFiles(input.references ?? [], true, create)
  const entries: Entry[] = [], checkedReferences: Entry[] = [], issues: Issue[] = []
  const zip = new JSZip()
  const paths = new Set([manifestName.toLowerCase()])
  const folders = new Set<string>()
  let totalBytes = 0
  const active = () => { if (signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Delivery preparation cancelled.') }
  for (const group of [{ items: files, include: true }, { items: references, include: false }]) {
    for (const item of group.items) {
      active()
      let loaded: LoadedFile
      try { loaded = await read(item.path) }
      catch (error) {
        if (error instanceof RuntimeError && ['CAPABILITY_DENIED', 'TASK_STOPPING', 'INVALID_ARGUMENT'].includes(error.code)) throw error
        issues.push({ path: item.path, check: 'unavailable', message: 'The selected file could not be read from this workspace.' })
        continue
      }
      const path = loaded.path.replaceAll('\\', '/')
      const key = path.normalize('NFC').toLowerCase()
      if (group.include) {
        const parts = key.split('/')
        let prefix = ''
        for (const part of parts.slice(0, -1)) {
          prefix = prefix ? prefix + '/' + part : part
          if (paths.has(prefix)) invalid('Conflicting file and directory in delivery: ' + path)
          folders.add(prefix)
        }
        if (paths.has(key) || folders.has(key)) invalid('Duplicate or reserved delivery path: ' + path)
        paths.add(key)
      }
      totalBytes += loaded.bytes.length
      if (totalBytes > maxReadBytes) throw new RuntimeError('PAYLOAD_LIMIT', 'Select up to 100 MiB of files and references per delivery.')
      const version = versionOf(loaded.bytes)
      if (item.version && item.version !== version) {
        issues.push({ path, check: 'changed-version', message: 'Saved bytes differ from the recorded version.' })
        continue
      }
      let inspection: Inspection
      try { inspection = await inspect(path, loaded.bytes) }
      catch (error) {
        issues.push({ path, check: 'cannot-reopen', message: error instanceof Error ? error.message : String(error) })
        continue
      }
      if (item.page !== undefined && inspection.format !== 'pdf') {
        issues.push({ path, check: 'page-requires-pdf', message: 'Remove the page number from this non-PDF reference.' })
        continue
      }
      if (item.page !== undefined && (inspection.pages === undefined || item.page > inspection.pages)) {
        issues.push({ path, check: 'invalid-reference-page', message: 'The recorded page is outside this saved PDF.' })
        continue
      }
      if (group.include && input.requireResolvedWordComments && inspection.pendingWordThreads) {
        issues.push({ path, check: 'unresolved-word-comments', message: String(inspection.pendingWordThreads) + ' unresolved Word comment threads.' })
      }
      const entry = { path, version, bytes: loaded.bytes.length, ...inspection, ...(item.page ? { page: item.page } : {}) }
      if (group.include) {
        entries.push(entry)
        if (create) zip.file(path, loaded.bytes, { createFolders: false })
      } else checkedReferences.push(entry)
    }
  }
  const manifest = { schemaVersion: 1, files: entries, references: checkedReferences,
    checks: { source: 'saved-disk-bytes', references: 'explicitly-listed-references', review: 'native-word-comment-threads',
      requireResolvedWordComments: input.requireResolvedWordComments === true } }
  if (issues.length) return { status: 'needs-review' as const, manifest, issues }
  if (!create) return { status: 'ready' as const, manifest, issues }
  active()
  const manifestText = JSON.stringify(manifest, null, 2) + '\n'
  zip.file(manifestName, manifestText)
  const bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE', platform: 'DOS' })
  const reopened = await JSZip.loadAsync(bytes)
  for (const entry of entries) {
    active()
    const member = reopened.file(entry.path)
    if (!member || versionOf(await member.async('nodebuffer')) !== entry.version)
      throw new RuntimeError('SAVE_FAILED', 'Failed to verify delivery member: ' + entry.path)
  }
  if (await reopened.file(manifestName)?.async('string') !== manifestText) throw new RuntimeError('SAVE_FAILED', 'Delivery manifest verification failed.')
  return { status: 'prepared' as const, manifest, issues, bytes }
}
