import { createHash } from 'node:crypto'
import { imageSizeFromBytes } from '@neuprose/pptx-render'

export type PresentationMode = 'native' | 'image-guided'
export interface PresentationCapabilities {
  text: boolean
  tools: boolean
  nativeExport: boolean
  image: boolean
  vision: boolean
}
export function selectPresentationMode(
  requested: 'auto' | PresentationMode,
  capabilities: PresentationCapabilities,
): { mode: PresentationMode; reason?: string } {
  if (!capabilities.text || !capabilities.tools || !capabilities.nativeExport)
    throw new Error('CAPABILITY_MISSING: text, tools and native export are required.')
  if (requested === 'native') return { mode: 'native' }
  if (capabilities.image && capabilities.vision) return { mode: 'image-guided' }
  const reason = !capabilities.image
    ? 'Image generation is unavailable.'
    : 'Visual image understanding is unavailable.'
  if (requested === 'image-guided') throw new Error(`CAPABILITY_MISSING: ${reason}`)
  return { mode: 'native', reason }
}
export interface GuidedReference {
  slideId: string
  resourceId: string
  sha256: string
  width: number
  height: number
  mime: 'image/png' | 'image/jpeg' | 'image/webp'
  description: unknown
}
export interface GuidedReferenceHost {
  generate(
    slideId: string,
    attempt: number,
  ): Promise<{ resourceId: string; bytes: Uint8Array; mime: GuidedReference['mime'] }>
  describe(resourceId: string, slideId: string): Promise<unknown>

  reserveAttempt(slideId: string): void
  acceptDirection(representatives: readonly GuidedReference[]): Promise<void>
}

export async function prepareGuidedReferences(
  slideIds: readonly string[],
  canvas: { width: number; height: number },
  host: GuidedReferenceHost,
  options: {
    representativeSlideIds?: readonly string[]
    maxAttemptsPerPage?: number
    signal?: AbortSignal
    existing?: readonly GuidedReference[]
  } = {},
): Promise<GuidedReference[]> {
  if (!slideIds.length || new Set(slideIds).size !== slideIds.length)
    throw new Error('INVALID_PLAN: nonempty unique slide IDs are required.')
  if (!(canvas.width > 0 && canvas.height > 0 && Number.isFinite(canvas.width / canvas.height)))
    throw new Error('INVALID_CANVAS')
  const attempts = options.maxAttemptsPerPage ?? 2
  if (!Number.isInteger(attempts) || attempts < 1 || attempts > 5) throw new Error('INVALID_BUDGET')
  const references = new Map<string, GuidedReference>()

  for (const reference of options.existing ?? [])
    if (slideIds.includes(reference.slideId))
      references.set(reference.slideId, structuredClone(reference))
  const representativeIds = [
    ...(options.representativeSlideIds ?? slideIds.slice(0, Math.min(3, slideIds.length))),
  ]
  if (
    !representativeIds.length ||
    representativeIds.length > Math.min(3, slideIds.length) ||
    representativeIds.some((id) => !slideIds.includes(id)) ||
    new Set(representativeIds).size !== representativeIds.length
  )
    throw new Error('INVALID_REPRESENTATIVE_PAGES')
  const makeReference = async (slideId: string): Promise<GuidedReference> => {
    const previous = references.get(slideId)
    if (previous) return previous
    let error: unknown
    for (let attempt = 1; attempt <= attempts; attempt++) {
      if (options.signal?.aborted) throw new Error('CANCELLED')
      host.reserveAttempt(slideId)
      try {
        const generated = await host.generate(slideId, attempt)
        if (options.signal?.aborted) throw new Error('CANCELLED')
        const bytes = generated.bytes
        const mime =
          bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47
            ? 'image/png'
            : bytes[0] === 0xff && bytes[1] === 0xd8
              ? 'image/jpeg'
              : String.fromCharCode(...bytes.slice(0, 4)) === 'RIFF' &&
                  String.fromCharCode(...bytes.slice(8, 12)) === 'WEBP'
                ? 'image/webp'
                : undefined
        const size = imageSizeFromBytes(bytes)
        if (
          mime !== generated.mime ||
          !size ||
          Math.abs(size.w / size.h / (canvas.width / canvas.height) - 1) > 0.02
        )
          throw new Error('IMAGE_FORMAT_OR_ASPECT_MISMATCH')
        const description = await host.describe(generated.resourceId, slideId)
        if (options.signal?.aborted) throw new Error('CANCELLED')
        if (description == null) throw new Error('VISION_EMPTY_RESULT')
        const reference: GuidedReference = {
          slideId,
          resourceId: generated.resourceId,
          sha256: createHash('sha256').update(bytes).digest('hex'),
          width: size.w,
          height: size.h,
          mime,
          description,
        }
        references.set(slideId, reference)
        return reference
      } catch (failure) {
        if (
          options.signal?.aborted ||
          (failure instanceof Error && failure.message === 'CANCELLED')
        )
          throw failure
        error = failure
      }
    }
    throw new Error(
      `REFERENCE_FAILED: ${slideId}: ${error instanceof Error ? error.message : String(error)}`,
    )
  }
  const representatives: GuidedReference[] = []
  for (const id of representativeIds) representatives.push(await makeReference(id))
  await host.acceptDirection(representatives)
  for (const id of slideIds) await makeReference(id)
  return slideIds.map((id) => references.get(id)!)
}
