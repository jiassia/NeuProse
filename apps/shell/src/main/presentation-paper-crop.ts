import { createHash } from 'node:crypto'
import { realpathSync } from 'node:fs'
import { extname, isAbsolute, relative, resolve, sep } from 'node:path'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'
import { cropPaperRegion, type PaperRegion } from '../../../../packages/pdf2docx/src/paper-region'
import type { PdfOcrReview } from '../../../pdf/src/shared/ipc'
import { paperCropAsset } from '../../../slides/src/main/agent-source-assets'
import { createAccessPolicy } from './agent-access-policy'
import { readSavedProjectFile } from './project-saved-file'
import { ensurePdfium } from './pdf2docx-local'

export const paperCropSchema = {
  type: 'object', additionalProperties: false, required: ['pdfPath'],
  properties: {
    pdfPath: { type: 'string', minLength: 1, maxLength: 512 },
    pageIndex: { type: 'integer', minimum: 0, description: 'Zero-based physical page. Required for normalizedBBox. Use it to narrow a reviewed label lookup.' },
    regionLabel: { type: 'string', maxLength: 128, description: 'For label lookup, give the exact saved reviewed figure or table label and omit normalizedBBox. With normalizedBBox this is a descriptive label.' },
    dpi: { type: 'integer', minimum: 220, maximum: 600 },
    normalizedBBox: { type: 'object', additionalProperties: false, required: ['x', 'y', 'w', 'h'], description: 'Measured box relative to the displayed page, origin top left.',
      properties: Object.fromEntries(['x', 'y', 'w', 'h'].map(k => [k, { type: 'number', minimum: 0, maximum: 1 }])) },
  },
}

export async function readResearchFile(root: () => string | undefined, file: unknown, extension: '.pdf' | '.pptx' | '.docx' | '.doc' | '.xlsx' | '.csv' | '.md' | '.tex' | '.jpeg' | '.jpg' | '.bmp' | '.webp' | '.png' | '.gif') {
  const directory = root()
  if (!directory || typeof file !== 'string' || file.length > 512 || extname(file).toLowerCase() !== extension)
    throw new Error('Select a ' + extension + ' file inside the active research folder')
  const path = resolve(directory, file)
  const subject = relative(directory, path)
  if (isAbsolute(subject) || subject.split(sep).some(s => !s || s.startsWith('.') || s === 'node_modules'))
    throw new Error('The source must be inside the selected research folder')
  const check = () => {
    if (root() !== directory) throw new Error('The active research folder changed')
    const canonical = createAccessPolicy({ authorizedRoots: () => [directory] }).check(path, 'read').path
    if (relative(resolve(realpathSync.native(directory), subject), canonical) !== '')
      throw new Error('Select the source directly rather than through a filesystem link')
    return canonical
  }
  const actual = check()
  const verify = () => { if (check() !== actual) throw new Error('The source PDF changed location') }
  const bytes = await readSavedProjectFile(actual, verify)
  return { bytes, sourcePath: subject.split(sep).join('/'), actual, verify }
}

type ReadPdfReview = (path: string, sourceSha256: string) => PdfOcrReview

export async function readPaperCrop(root: () => string | undefined, input: Record<string, unknown>, readReview?: ReadPdfReview) {
  const { pageIndex, normalizedBBox, dpi } = input
  const label = input.regionLabel ?? ''
  if (typeof label !== 'string' || label.length > 128 || /[\r\n]/.test(label))
    throw new RuntimeError('INVALID_ARGUMENT', 'Invalid figure or table label')
  if (pageIndex !== undefined && (typeof pageIndex !== 'number' || !Number.isSafeInteger(pageIndex) || pageIndex < 0))
    throw new RuntimeError('INVALID_ARGUMENT', 'Provide a valid zero-based physical page index')
  if (normalizedBBox === undefined && !label.trim())
    throw new RuntimeError('INVALID_ARGUMENT', 'Provide a saved reviewed label or a measured page and bounding box')
  const { bytes, sourcePath, actual, verify } = await readResearchFile(root, input.pdfPath, '.pdf')
  const engine = await ensurePdfium()
  verify()
  const cropDpi = dpi as number | undefined
  if (normalizedBBox !== undefined) {
    if (pageIndex === undefined) throw new RuntimeError('INVALID_ARGUMENT', 'Provide the zero-based physical page index for this bounding box')
    const crop = cropPaperRegion(engine, bytes, { pageIndex,
      normalizedBBox: normalizedBBox as PaperRegion['normalizedBBox'], dpi: cropDpi })
    return describeCrop(crop, sourcePath, label)
  }
  const review = readReview?.(actual, createHash('sha256').update(bytes).digest('hex'))
  if (review?.status === 'stale')
    throw new RuntimeError('CONFLICT', 'The PDF changed since its regions were reviewed. Review the current PDF or supply a measured bounding box.')
  const labelKey = label.trim().normalize('NFC')
  const matches = review?.regions?.filter(region => !region.feedback?.unreadable &&
    region.label?.trim().normalize('NFC') === labelKey && (pageIndex === undefined || region.page === pageIndex + 1)) ?? []
  if (review?.status !== 'confirmed' || matches.length === 0)
    throw new RuntimeError('RESOURCE_NOT_FOUND', 'No readable region with this label was reviewed for the selected PDF version and page. Supply a measured bounding box or save the reviewed region in the PDF editor.')
  if (matches.length > 1)
    throw new RuntimeError('CONFLICT', 'The reviewed label matches multiple regions. Supply its physical page index or a measured bounding box.')
  const region = matches[0]!
  const crop = cropPaperRegion(engine, bytes, { pageIndex: region.page - 1, pdfRect: region.rect, dpi: cropDpi })
  const result = describeCrop(crop, sourcePath, region.label ?? label)
  return { ...result, evidence: { ...result.evidence, reviewedRegionId: region.id, reviewRevision: review.revision } }
}

function describeCrop(crop: ReturnType<typeof cropPaperRegion>, sourcePath: string, label: string) {
  return { crop, asset: paperCropAsset(crop, sourcePath, label), evidence: {
    sourcePath, pageIndex: crop.pageIndex, regionLabel: label, sha256: crop.sourceSha256,
    normalizedBBox: crop.normalizedBBox,
  } }
}
