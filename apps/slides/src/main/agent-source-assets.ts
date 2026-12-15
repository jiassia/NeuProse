import { createHash } from 'node:crypto'
import {
  elementDurableId,
  slideDurableId,
  type Fill,
  type GroupElement,
  type PictureElement,
  type SlideElement,
} from '@neuprose/pptx-engine'
import {
  freezeSourceAsset,
  inspectSourceImage,
  type SourceAssetSnapshot,
  type SourceAssetCrop,
} from '@neuprose/pipelines/slides'
import type { Session } from './session-state'

export interface SlidesSourceAssetOmission {
  readonly slideId: string
  readonly elementId?: string
  readonly usage: 'picture' | 'shape-fill' | 'background'
  readonly code: string
  readonly message: string
}
export interface SlidesSourceAssetExtraction {
  readonly assets: readonly Readonly<SourceAssetSnapshot>[]
  readonly assetCoverage: {
    readonly complete: boolean
    readonly discovered: number
    readonly captured: number
    readonly totalOriginalBytes: number
    readonly omissions: readonly SlidesSourceAssetOmission[]
  }
}
export interface SlidesSourceAssetIdentity {
  readonly documentId: string
  readonly revision: string
}
export interface SlidesSourceAssetLimits {
  maxAssetBytes?: number
  maxTotalBytes?: number
  maxAssets?: number
}

const pt = (emu: number) => emu / 12700
const digest = (value: string | Uint8Array) => createHash('sha256').update(value).digest('hex')
const frame = (offset: { x: number; y: number; cx: number; cy: number }) => ({
  x: pt(offset.x),
  y: pt(offset.y),
  width: pt(offset.cx),
  height: pt(offset.cy),
})

export function researchPictureAsset(input: { data: Uint8Array; resourceId: string; documentKind: 'pdf' | 'docs' | 'image';
  documentId: string; revision: string; label: string; widthPt?: number; heightPt?: number }) {
  const info = inspectSourceImage(input.data)
  return freezeSourceAsset({
    resourceId: input.resourceId, sha256: digest(input.data), byteLength: input.data.length,
    bytesBase64: Buffer.from(input.data).toString('base64'), ...info,
    semanticSource: { documentKind: input.documentKind, documentId: input.documentId, revision: input.revision,
      usage: 'picture', kind: 'source-figure', label: input.label.slice(0, 1024) },
    cropSource: { fit: 'preserve', framePt: { x: 0, y: 0, width: input.widthPt ?? info.width * 0.75,
      height: input.heightPt ?? info.height * 0.75 }, rotationDegrees: 0, flipH: false, flipV: false },
  }, { maxBytes: 30 * 1024 * 1024, maxPixels: 40_000_000 })
}

export function paperCropAsset(crop: ReturnType<typeof import('../../../../packages/pdf2docx/src/paper-region').cropPaperRegion>,
  sourcePath: string, label: string) {
  return researchPictureAsset({ data: crop.data, resourceId: crop.assetId, documentKind: 'pdf', documentId: sourcePath,
    revision: crop.sourceSha256, label: label || 'p.' + (crop.pageIndex + 1),
    widthPt: crop.pixelWidth * 72 / crop.dpi, heightPt: crop.pixelHeight * 72 / crop.dpi })
}
function alignment(value: string): NonNullable<SourceAssetCrop['tile']>['alignment'] {
  if (!['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'].includes(value))
    throw new Error('SOURCE_CROP_INVALID: unsupported tile alignment')
  return value as NonNullable<SourceAssetCrop['tile']>['alignment']
}
function tileFromPicture(
  picture: PictureElement,
): NonNullable<SourceAssetCrop['tile']> | undefined {
  if (!picture.tile) return undefined
  const tileTag = /<a:tile\b([^>]*?)(?:\/?>)/.exec(picture.anchor.originalXml)?.[1] ?? ''
  const attribute = (name: string): string | undefined =>
    new RegExp(`\\b${name}=["']([^"']*)["']`).exec(tileTag)?.[1]
  const finite = (name: string, fallback: number) => {
    const value = Number(attribute(name) ?? fallback)
    if (!Number.isFinite(value))
      throw new Error('SOURCE_CROP_INVALID: nonfinite picture tile coordinate')
    return value
  }
  const flip = attribute('flip')
  return {
    txEmu: finite('tx', 0),
    tyEmu: finite('ty', 0),
    scaleX: finite('sx', 100000) / 100000,
    scaleY: finite('sy', 100000) / 100000,
    alignment: alignment(attribute('algn') ?? 'tl'),
    ...(flip === 'none' || flip === 'x' || flip === 'y' || flip === 'xy' ? { flip } : {}),
  }
}

export function extractSlidesSourceAssets(
  session: Pick<Session, 'opened'>,
  identity: SlidesSourceAssetIdentity,
  limits: SlidesSourceAssetLimits = {},
): SlidesSourceAssetExtraction {
  if (!identity.documentId || !identity.revision)
    throw new Error('INVALID_ARGUMENT: source asset identity is required')
  const maxAssetBytes = limits.maxAssetBytes ?? 16 * 1024 * 1024
  const maxTotalBytes = limits.maxTotalBytes ?? 64 * 1024 * 1024
  const maxAssets = limits.maxAssets ?? 1000
  if ([maxAssetBytes, maxTotalBytes, maxAssets].some((n) => !Number.isSafeInteger(n) || n < 1))
    throw new Error('INVALID_ARGUMENT: invalid source asset budget')
  const assets: Readonly<SourceAssetSnapshot>[] = []
  const omissions: SlidesSourceAssetOmission[] = []
  let totalOriginalBytes = 0,
    discovered = 0
  const capture = (
    mediaRef: string,
    slideId: string,
    elementId: string | undefined,
    usage: SlidesSourceAssetOmission['usage'],
    cropSource: SourceAssetCrop,
    label?: string,
    origin: 'slide' | 'layout-or-master' = 'slide',
  ) => {
    discovered++
    const omit = (code: string, message: string) =>
      omissions.push(
        Object.freeze({ slideId, ...(elementId ? { elementId } : {}), usage, code, message }),
      )
    try {
      if (assets.length >= maxAssets) {
        omit('SOURCE_ASSET_COUNT_LIMIT', 'Source image count exceeds the snapshot budget.')
        return
      }

      const nativeBytes = session.opened.archive.readBytes(mediaRef)
      if (!nativeBytes) {
        omit('SOURCE_ASSET_MISSING', 'The native image resource is unavailable.')
        return
      }
      if (
        nativeBytes.byteLength > maxAssetBytes ||
        totalOriginalBytes + nativeBytes.byteLength > maxTotalBytes
      ) {
        omit('SOURCE_ASSET_BYTE_LIMIT', 'Original image bytes exceed the snapshot budget.')
        return
      }
      const bytes = new Uint8Array(nativeBytes).slice()
      const info = inspectSourceImage(bytes)
      const sha256 = digest(bytes)
      const resourceId = `source-asset:${digest(JSON.stringify([identity.documentId, identity.revision, slideId, elementId ?? null, usage, origin, sha256])).slice(0, 48)}`
      const asset = freezeSourceAsset(
        {
          resourceId,
          sha256,
          byteLength: bytes.byteLength,
          bytesBase64: Buffer.from(bytes).toString('base64'),
          ...info,
          semanticSource: {
            documentKind: 'slides',
            documentId: identity.documentId,
            revision: identity.revision,
            slideId,
            ...(elementId ? { elementId } : {}),
            usage,
            kind: usage === 'background' ? 'background' : 'unknown',
            origin,
            ...(label ? { label: label.slice(0, 256) } : {}),
          },
          cropSource,
        },
        { maxBytes: maxAssetBytes },
      )
      assets.push(asset)
      totalOriginalBytes += bytes.byteLength
    } catch (error) {
      const code =
        error && typeof error === 'object' && 'code' in error
          ? String(error.code)
          : 'SOURCE_ASSET_UNSUPPORTED'

      omit(
        code,
        'The original image format or native crop cannot be captured with verified metadata.',
      )
    }
  }
  const crop = (element: SlideElement): SourceAssetCrop => ({
    fit: 'preserve',
    framePt: frame(element.transform.offset),
    rotationDegrees: element.transform.rot / 60000,
    flipH: element.transform.flipH,
    flipV: element.transform.flipV,
  })
  const imageFill = (
    fill: Fill | undefined,
    slideId: string,
    element: SlideElement | undefined,
    sourceCrop: SourceAssetCrop,
    origin: 'slide' | 'layout-or-master' = 'slide',
  ) => {
    if (fill?.type !== 'image') return
    const tile =
      fill.mode === 'tile'
        ? {
            txEmu: fill.tile?.tx ?? 0,
            tyEmu: fill.tile?.ty ?? 0,
            scaleX: fill.tile?.sx ?? 1,
            scaleY: fill.tile?.sy ?? 1,
            alignment: alignment(fill.tile?.algn ?? 'tl'),
          }
        : undefined
    capture(
      fill.mediaRef,
      slideId,
      element ? (elementDurableId(element) ?? element.id) : undefined,
      element ? 'shape-fill' : 'background',
      {
        ...sourceCrop,
        ...(tile ? { tile } : {}),
        ...(fill.alpha !== undefined ? { opacity: fill.alpha } : {}),
        ...(fill.fillRect ? { fillRect: { ...fill.fillRect } } : {}),
      },
      element?.name,
      origin,
    )
  }
  const visit = (
    elements: readonly SlideElement[],
    slideId: string,
    groupChain: readonly GroupElement[] = [],
    origin: 'slide' | 'layout-or-master' = 'slide',
  ) => {
    for (const element of elements) {
      const elementId = elementDurableId(element) ?? element.id
      if (element.redact) {
        if (element.type === 'picture') {
          discovered++
          omissions.push(
            Object.freeze({
              slideId,
              elementId,
              usage: 'picture',
              code: 'SOURCE_ASSET_WITHHELD',
              message: 'This picture is withheld from the Agent.',
            }),
          )
        }
        continue
      }
      if (element.type === 'group') {
        visit(element.children, slideId, [...groupChain, element], origin)
        continue
      }
      const sourceCrop = crop(element)
      if (groupChain.length) {

        Object.assign(sourceCrop, {
          coordinateSpace: 'group',
          groupChain: groupChain.map((group) => ({
            elementId: elementDurableId(group) ?? group.id,
            framePt: frame(group.transform.offset),
            childFramePt: frame(
              group.childOffset ?? {
                x: 0,
                y: 0,
                cx: group.transform.offset.cx,
                cy: group.transform.offset.cy,
              },
            ),
            rotationDegrees: group.transform.rot / 60000,
            flipH: group.transform.flipH,
            flipV: group.transform.flipV,
          })),
        })
      }
      if (element.type === 'picture' && !element.media && !element.model3d) {
        capture(
          element.mediaRef,
          slideId,
          elementId,
          'picture',
          {
            ...sourceCrop,
            ...(element.srcRect ? { srcRect: { ...element.srcRect } } : {}),
            ...(element.tile ? { tile: tileFromPicture(element) } : {}),
            ...(element.opacity !== undefined ? { opacity: element.opacity } : {}),
          },
          element.name,
          origin,
        )
      } else if (element.type === 'text' || element.type === 'shape' || element.type === 'picture')
        imageFill(element.fill, slideId, element, sourceCrop, origin)
    }
  }
  for (const slide of session.opened.deck.slides) {
    const slideId = slideDurableId(slide)
    imageFill(
      slide.background,
      slideId,
      undefined,
      {
        fit: 'preserve',
        framePt: {
          x: 0,
          y: 0,
          width: pt(session.opened.deck.size.cx),
          height: pt(session.opened.deck.size.cy),
        },
        rotationDegrees: 0,
        flipH: false,
        flipV: false,
      },
      slide.bgOwn ? 'slide' : 'layout-or-master',
    )
    if (!slide.masterSpHidden) visit(slide.decorations ?? [], slideId, [], 'layout-or-master')
    visit(slide.elements, slideId)
  }
  return Object.freeze({
    assets: Object.freeze(assets),
    assetCoverage: Object.freeze({
      complete: omissions.length === 0,
      discovered,
      captured: assets.length,
      totalOriginalBytes,
      omissions: Object.freeze(omissions),
    }),
  })
}
