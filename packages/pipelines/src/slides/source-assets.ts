import {
  inspectSourceImage,
  SourceAssetError,
  type SourceImageMetadata,
} from './source-image-metadata'
export { inspectSourceImage, SourceAssetError } from './source-image-metadata'
export type { SourceImageMime, SourceImageMetadata } from './source-image-metadata'
import { createHash } from 'node:crypto'

export interface SourceAssetRect {
  readonly l: number
  readonly t: number
  readonly r: number
  readonly b: number
}
export interface SourceAssetFrame {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}
export interface SourceAssetGroupTransform {
  readonly elementId: string
  readonly framePt: SourceAssetFrame
  readonly childFramePt: SourceAssetFrame
  readonly rotationDegrees: number
  readonly flipH: boolean
  readonly flipV: boolean
}
export interface SourceAssetCrop {
  readonly fit: 'preserve'
  readonly srcRect?: SourceAssetRect
  readonly tile?: {
    readonly txEmu: number
    readonly tyEmu: number
    readonly scaleX: number
    readonly scaleY: number
    readonly alignment: 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br'
    readonly flip?: 'none' | 'x' | 'y' | 'xy'
  }

  readonly framePt: SourceAssetFrame
  readonly coordinateSpace?: 'page' | 'group'
  readonly groupChain?: readonly SourceAssetGroupTransform[]
  readonly rotationDegrees: number
  readonly flipH: boolean
  readonly flipV: boolean
  readonly opacity?: number
  readonly fillRect?: SourceAssetRect
}

export interface SourceAssetSnapshot extends SourceImageMetadata {
  readonly resourceId: string
  readonly sha256: string
  readonly byteLength: number
  readonly bytesBase64: string
  readonly semanticSource: {
    readonly documentKind: 'docs' | 'slides' | 'sheets' | 'markdown' | 'pdf' | 'image'
    readonly documentId: string
    readonly revision: string
    readonly slideId?: string
    readonly elementId?: string
    readonly usage: 'picture' | 'shape-fill' | 'background'
    readonly kind: 'photo' | 'illustration' | 'source-figure' | 'logo' | 'background' | 'unknown'
    readonly label?: string
    readonly origin?: 'slide' | 'layout-or-master'
  }
  readonly cropSource: SourceAssetCrop
}
export interface SourceAssetLimits {
  readonly maxBytes?: number
  readonly maxPixels?: number
}
export interface SourceAssetOmission {
  readonly slideId?: string
  readonly elementId?: string
  readonly usage: 'picture' | 'shape-fill' | 'background'
  readonly code: string
  readonly message: string
}
export interface SourceAssetCoverage {
  readonly complete: boolean
  readonly discovered: number
  readonly captured: number
  readonly totalOriginalBytes: number
  readonly omissions: readonly SourceAssetOmission[]
}
const MAX_BYTES = 64 * 1024 * 1024,
  MAX_PIXELS = 100_000_000
function invalid(message: string): never {
  throw new SourceAssetError('INVALID_SOURCE_ASSET', message)
}

function object(value: unknown, keys: string[], required = keys): Record<string, unknown> {
  if (
    !value ||
    typeof value !== 'object' ||
    Array.isArray(value) ||
    (Object.getPrototypeOf(value) !== Object.prototype && Object.getPrototypeOf(value) !== null)
  )
    invalid('Expected a plain JSON object')
  const input = value as Record<string, unknown>,
    out: Record<string, unknown> = Object.create(null)
  for (const key of Reflect.ownKeys(input)) {
    if (typeof key !== 'string' || !keys.includes(key))
      invalid(`Unknown source asset field ${String(key)}`)
    const descriptor = Object.getOwnPropertyDescriptor(input, key)
    if (!descriptor || !('value' in descriptor)) invalid('Source asset accessors are forbidden')
    out[key] = descriptor.value
  }
  for (const key of required)
    if (!Object.hasOwn(out, key)) invalid(`Missing source asset field ${key}`)
  return out
}
function number(value: unknown, label: string, min = -1e9, max = 1e9): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max)
    invalid(`${label} is outside its finite bounds`)
  return value
}
function string(value: unknown, label: string, max = 512): string {
  if (typeof value !== 'string' || !value.length || value.length > max)
    invalid(`${label} must be a bounded nonempty string`)
  return value
}
function boolean(value: unknown, label: string): boolean {
  if (typeof value !== 'boolean') invalid(`${label} must be boolean`)
  return value
}
function oneOf<const T extends string>(value: unknown, allowed: readonly T[], label: string): T {
  if (typeof value !== 'string' || !allowed.includes(value as T)) invalid(`Unknown ${label}`)
  return value as T
}
function cropRect(value: unknown, label: string): SourceAssetRect {
  const input = object(value, ['l', 't', 'r', 'b'])
  const out = {
    l: number(input.l, label + '.l', -100, 1),
    t: number(input.t, label + '.t', -100, 1),
    r: number(input.r, label + '.r', -100, 1),
    b: number(input.b, label + '.b', -100, 1),
  }
  if (out.l + out.r >= 1 || out.t + out.b >= 1) invalid(`${label} removes the complete image area`)
  return Object.freeze(out)
}
function frameRect(value: unknown, label: string): SourceAssetFrame {
  const frame = object(value, ['x', 'y', 'width', 'height'])
  return Object.freeze({
    x: number(frame.x, label + '.x'),
    y: number(frame.y, label + '.y'),
    width: number(frame.width, label + '.width', Number.MIN_VALUE),
    height: number(frame.height, label + '.height', Number.MIN_VALUE),
  })
}
export function freezeSourceCrop(data: SourceAssetCrop): SourceAssetCrop {
  const input = object(
    data,
    [
      'fit',
      'srcRect',
      'tile',
      'framePt',
      'rotationDegrees',
      'flipH',
      'flipV',
      'opacity',
      'fillRect',
      'coordinateSpace',
      'groupChain',
    ],
    ['fit', 'framePt', 'rotationDegrees', 'flipH', 'flipV'],
  )
  oneOf(input.fit, ['preserve'], 'crop fit')
  const output: SourceAssetCrop = {
    fit: 'preserve',
    framePt: frameRect(input.framePt, 'framePt'),
    rotationDegrees: number(input.rotationDegrees, 'rotationDegrees', -360000, 360000),
    flipH: boolean(input.flipH, 'flipH'),
    flipV: boolean(input.flipV, 'flipV'),
    ...(input.srcRect !== undefined ? { srcRect: cropRect(input.srcRect, 'srcRect') } : {}),
    ...(input.fillRect !== undefined ? { fillRect: cropRect(input.fillRect, 'fillRect') } : {}),
    ...(input.opacity !== undefined ? { opacity: number(input.opacity, 'opacity', 0, 1) } : {}),
    ...(input.coordinateSpace !== undefined
      ? { coordinateSpace: oneOf(input.coordinateSpace, ['page', 'group'], 'coordinate space') }
      : {}),
  }
  if (input.tile !== undefined) {
    const tile = object(
      input.tile,
      ['txEmu', 'tyEmu', 'scaleX', 'scaleY', 'alignment', 'flip'],
      ['txEmu', 'tyEmu', 'scaleX', 'scaleY', 'alignment'],
    )
    Object.assign(output, {
      tile: Object.freeze({
        txEmu: number(tile.txEmu, 'tile.txEmu'),
        tyEmu: number(tile.tyEmu, 'tile.tyEmu'),
        scaleX: number(tile.scaleX, 'tile.scaleX', Number.MIN_VALUE, 1000),
        scaleY: number(tile.scaleY, 'tile.scaleY', Number.MIN_VALUE, 1000),
        alignment: oneOf(
          tile.alignment,
          ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'],
          'tile alignment',
        ),
        ...(tile.flip !== undefined
          ? { flip: oneOf(tile.flip, ['none', 'x', 'y', 'xy'], 'tile flip') }
          : {}),
      }),
    })
  }
  if (input.groupChain !== undefined) {
    if (!Array.isArray(input.groupChain) || input.groupChain.length > 32)
      invalid('groupChain exceeds its bounded transform depth')
    const groups: SourceAssetGroupTransform[] = []
    for (let index = 0; index < input.groupChain.length; index++) {
      const descriptor = Object.getOwnPropertyDescriptor(input.groupChain, String(index))
      if (!descriptor || !('value' in descriptor)) invalid('groupChain must be a dense JSON array')
      const group = object(descriptor.value, [
        'elementId',
        'framePt',
        'childFramePt',
        'rotationDegrees',
        'flipH',
        'flipV',
      ])
      groups.push(
        Object.freeze({
          elementId: string(group.elementId, 'group.elementId', 128),
          framePt: frameRect(group.framePt, 'group.framePt'),
          childFramePt: frameRect(group.childFramePt, 'group.childFramePt'),
          rotationDegrees: number(group.rotationDegrees, 'group.rotationDegrees', -360000, 360000),
          flipH: boolean(group.flipH, 'group.flipH'),
          flipV: boolean(group.flipV, 'group.flipV'),
        }),
      )
    }
    Object.assign(output, { groupChain: Object.freeze(groups) })
  }
  return Object.freeze(output)
}

export function freezeSourceAsset(
  data: SourceAssetSnapshot,
  limits: SourceAssetLimits = {},
): SourceAssetSnapshot {
  const input = object(data, [
    'resourceId',
    'sha256',
    'byteLength',
    'mime',
    'width',
    'height',
    'bytesBase64',
    'semanticSource',
    'cropSource',
  ])
  const maxBytes = limits.maxBytes ?? MAX_BYTES,
    maxPixels = limits.maxPixels ?? MAX_PIXELS
  if (
    !Number.isSafeInteger(maxBytes) ||
    maxBytes < 1 ||
    maxBytes > MAX_BYTES ||
    !Number.isSafeInteger(maxPixels) ||
    maxPixels < 1 ||
    maxPixels > MAX_PIXELS
  )
    invalid('Invalid source asset budgets')
  const resourceId = string(input.resourceId, 'resourceId', 128)
  if (!/^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/.test(resourceId))
    invalid('resourceId must be an opaque identity')
  const sha256 = string(input.sha256, 'sha256', 64)
  if (!/^[a-f0-9]{64}$/.test(sha256)) invalid('sha256 must be a lowercase SHA-256 digest')
  const byteLength = number(input.byteLength, 'byteLength', 1, maxBytes)
  if (!Number.isSafeInteger(byteLength)) invalid('byteLength must be an integer')
  const b64 = string(input.bytesBase64, 'bytesBase64', Math.ceil(maxBytes / 3) * 4)
  if (
    b64.length > Math.ceil(maxBytes / 3) * 4 ||
    !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(b64)
  )
    invalid('bytesBase64 must contain canonical bounded base64')
  const bytes = Buffer.from(b64, 'base64')
  if (bytes.length > maxBytes)
    throw new SourceAssetError('SOURCE_ASSET_LIMIT', 'Source image exceeds the byte budget')
  if (
    bytes.toString('base64') !== b64 ||
    bytes.length !== byteLength ||
    createHash('sha256').update(bytes).digest('hex') !== sha256
  )
    throw new SourceAssetError(
      'SOURCE_ASSET_MISMATCH',
      'Source image bytes differ from their immutable identity',
    )
  const metadata = inspectSourceImage(bytes)
  if (metadata.width * metadata.height > maxPixels)
    throw new SourceAssetError(
      'SOURCE_ASSET_LIMIT',
      'Source image exceeds the pixel budget',
      metadata.mime,
    )
  if (
    input.mime !== metadata.mime ||
    input.width !== metadata.width ||
    input.height !== metadata.height
  )
    throw new SourceAssetError(
      'SOURCE_ASSET_MISMATCH',
      'Source image MIME or dimensions differ from actual bytes',
      metadata.mime,
    )
  const semantic = object(
    input.semanticSource,
    [
      'documentKind',
      'documentId',
      'revision',
      'slideId',
      'elementId',
      'usage',
      'kind',
      'label',
      'origin',
    ],
    ['documentKind', 'documentId', 'revision', 'usage', 'kind'],
  )
  const semanticSource = Object.freeze({
    documentKind: oneOf(
      semantic.documentKind,
      ['docs', 'slides', 'sheets', 'markdown', 'pdf', 'image'],
      'document kind',
    ),
    documentId: string(semantic.documentId, 'documentId', 512),
    revision: string(semantic.revision, 'revision', 512),
    usage: oneOf(semantic.usage, ['picture', 'shape-fill', 'background'], 'source usage'),
    kind: oneOf(
      semantic.kind,
      ['photo', 'illustration', 'source-figure', 'logo', 'background', 'unknown'],
      'source kind',
    ),
    ...(semantic.slideId !== undefined
      ? { slideId: string(semantic.slideId, 'slideId', 128) }
      : {}),
    ...(semantic.elementId !== undefined
      ? { elementId: string(semantic.elementId, 'elementId', 128) }
      : {}),
    ...(semantic.label !== undefined ? { label: string(semantic.label, 'label', 1024) } : {}),
    ...(semantic.origin !== undefined
      ? { origin: oneOf(semantic.origin, ['slide', 'layout-or-master'], 'source origin') }
      : {}),
  })
  return Object.freeze({
    resourceId,
    sha256,
    byteLength,
    bytesBase64: b64,
    ...metadata,
    semanticSource,
    cropSource: freezeSourceCrop(input.cropSource as SourceAssetCrop),
  })
}
