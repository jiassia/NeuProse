import type { Editor } from '@tiptap/core'
import type { FileActionContext } from '../file-actions'
import type { AgentWorkspaceBinding } from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import { inspectSourceImage } from '../../../../../packages/pipelines/src/slides/source-image-metadata'
import type {
  SourceAssetSnapshot,
  SourceAssetCoverage,
  SourceAssetOmission,
  SourceAssetCrop,
} from '../../../../../packages/pipelines/src/slides/source-assets'
import { REDACT_MARK } from './redact'
import { resolveHf } from '../hf-sections'
import { hfEditText } from '../editor/hf-text'

export function docsSourceHeaderFooter(context: FileActionContext) {
  const state = {
    sections: context.sections ?? [],
    edits: context.sectionHfEdits ?? {},
    links: context.hfLinks ?? {},
    docStrips: { header: context.header, footer: context.footer, variants: context.hfVariants },
    parsed: context.doc?.parsed,
  }
  const stories = []
  const seen = new Set<string>()
  for (let section = 0; section < Math.max(1, state.sections.length); section++) {
    for (const kind of ['header', 'footer'] as const) {
      for (const variant of ['default', 'first', 'even'] as const) {
        if (variant === 'first' && !(state.sections[section]?.titlePg ?? context.titlePg)) continue
        if (variant === 'even' && !context.evenOddHf) continue
        const resolved = resolveHf(state, section, kind, variant)
        const id = `header-footer:${resolved.owner}:${kind}:${variant}`
        if (seen.has(id)) continue
        seen.add(id)
        stories.push({
          id,
          text: resolved.value ? hfEditText(resolved.value) : '',
          value: resolved.value,
          images: resolved.images ?? [],
        })
      }
    }
  }
  return stories
}

const MAX_IMAGE_BYTES = 16 * 1024 * 1024
const MAX_TOTAL_BYTES = 64 * 1024 * 1024
type Candidate = {
  id: string
  url: string
  width?: number
  height?: number
  crop?: SourceAssetCrop['srcRect']
  fillRect?: SourceAssetCrop['fillRect']
  rotation?: number
  flipH?: boolean
  flipV?: boolean
  x?: number
  y?: number
  unsupported?: boolean
  usage?: 'picture' | 'shape-fill'
}

async function originalBytes(url: string): Promise<Uint8Array> {
  if (url.startsWith('data:')) {
    const match = /^data:image\/[a-z0-9.+-]+;base64,([a-z0-9+/=\s]+)$/i.exec(url)
    if (!match || match[1].length > Math.ceil(MAX_IMAGE_BYTES / 3) * 4 + 4096)
      throw new Error('Unsupported or oversized inline image')
    const decoded = atob(match[1].replace(/\s/g, ''))
    return Uint8Array.from(decoded, (character) => character.charCodeAt(0))
  }
  if (!/^(?:blob:|neuprose-docx-media:\/\/)/i.test(url))
    throw new Error('Original image is not available from owned document media')
  const response = await fetch(url)
  if (!response.ok || !response.body) throw new Error('Original document media could not be read')
  const reader = response.body.getReader(),
    chunks: Uint8Array[] = []
  let length = 0
  try {
    for (;;) {
      const chunk = await reader.read()
      if (chunk.done) break
      length += chunk.value.byteLength
      if (length > MAX_IMAGE_BYTES) throw new Error('Original image exceeds the source byte limit')
      chunks.push(chunk.value)
    }
  } finally {
    await reader.cancel().catch(() => {})
  }
  const bytes = new Uint8Array(length)
  let offset = 0
  for (const chunk of chunks) {
    bytes.set(chunk, offset)
    offset += chunk.byteLength
  }
  return bytes
}
function base64(bytes: Uint8Array): string {
  let binary = ''
  for (let offset = 0; offset < bytes.length; offset += 32768)
    binary += String.fromCharCode(...bytes.subarray(offset, offset + 32768))
  return btoa(binary)
}
function inlineCrop(xml: unknown): Candidate['crop'] {
  if (typeof xml !== 'string' || !xml.includes('srcRect')) return undefined
  const element = new DOMParser()
    .parseFromString(
      `<root xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${xml}</root>`,
      'application/xml',
    )
    .getElementsByTagNameNS('*', 'srcRect')[0]
  if (!element) return undefined
  return {
    l: Number(element.getAttribute('l') ?? 0) / 100000,
    t: Number(element.getAttribute('t') ?? 0) / 100000,
    r: Number(element.getAttribute('r') ?? 0) / 100000,
    b: Number(element.getAttribute('b') ?? 0) / 100000,
  }
}

export async function readDocsSourceAssets(
  editor: Editor,
  context: FileActionContext,
  binding: AgentWorkspaceBinding,
  revision: string,
): Promise<{ assets: SourceAssetSnapshot[]; assetCoverage: SourceAssetCoverage }> {
  const candidates: Candidate[] = []
  const omissions: SourceAssetOmission[] = []
  editor.state.doc.descendants((node, position) => {
    if (node.marks.some((mark) => mark.type.name === REDACT_MARK) || node.attrs.redact) return false
    const attrs = node.attrs
    for (const [index, box] of (
      (attrs.textboxes ?? attrs.boxes ?? []) as Array<Record<string, unknown>>
    ).entries()) {
      if (typeof box.fillImageDataUrl === 'string')
        candidates.push({
          id: `body:${position}:box:${index}`,
          url: box.fillImageDataUrl,
          usage: 'shape-fill',
          width: typeof box.widthPx === 'number' ? box.widthPx : undefined,
          height: typeof box.heightPx === 'number' ? box.heightPx : undefined,
          x: typeof box.xPx === 'number' ? box.xPx : undefined,
          y: typeof box.yPx === 'number' ? box.yPx : undefined,
          rotation: typeof box.rotDeg === 'number' ? box.rotDeg : undefined,
          flipH: !!box.flipH,
          flipV: !!box.flipV,
          unsupported: !!box.fillTile,
        })
    }
    if (node.type.name === 'docInlineImage' && !attrs.rule)
      candidates.push({
        id: `body:${position}`,
        url: attrs.dataUrl,
        width: attrs.widthPx,
        height: attrs.heightPx,
        crop: inlineCrop(attrs.xml),
        rotation: attrs.rotDeg,
        flipH: attrs.flipH,
        flipV: attrs.flipV,
        unsupported: !!attrs.layers?.length,
      })
    else if (node.type.name === 'docProtected' && (attrs.imageDataUrl || attrs.genImage)) {
      const replacement = attrs.imageReplace ?? attrs.genImage
      candidates.push({
        id: `body:${position}`,
        url: replacement
          ? `data:${replacement.mime};base64,${replacement.base64}`
          : attrs.imageDataUrl,
        width: attrs.imageWidthPx,
        height: attrs.imageHeightPx,
        crop: attrs.imageCrop ?? undefined,
        fillRect: attrs.imageFillRect ?? undefined,
        rotation: attrs.imageRotDeg,
        flipH: attrs.imageFlipH,
        flipV: attrs.imageFlipV,
        unsupported: !!attrs.imageEffects || attrs.blockType !== 'image',
      })
    }
    return true
  })
  for (const story of docsSourceHeaderFooter(context)) {
    for (const [index, image] of story.images.entries()) {
      if (image.wordArt) continue
      candidates.push({
        id: `${story.id}:${index}`,
        url: image.dataUrl,
        width: image.widthPx,
        height: image.heightPx,
        crop: image.crop,
        rotation: image.rotationDeg,
        x: image.posXPx,
        y: image.posYPx,
        unsupported: !!image.washout,
      })
    }
    for (const [id, image] of Object.entries(story.value?.newPictures ?? {}))
      candidates.push({
        id: `${story.id}:new:${id}`,
        url: `data:${image.mime};base64,${image.base64}`,
      })
  }
  const assets: SourceAssetSnapshot[] = []
  let totalOriginalBytes = 0
  for (const candidate of candidates) {
    try {
      if (assets.length >= 500 || candidate.unsupported)
        throw new Error(
          candidate.unsupported
            ? 'Source image contains effects or grouped layers that this source projection cannot preserve'
            : 'Source image count exceeds the capture limit',
        )
      const bytes = await originalBytes(candidate.url)
      if (
        bytes.byteLength > MAX_IMAGE_BYTES ||
        totalOriginalBytes + bytes.byteLength > MAX_TOTAL_BYTES
      )
        throw new Error('Original images exceed the source byte limit')
      const metadata = inspectSourceImage(bytes)
      if (metadata.width * metadata.height > 40_000_000)
        throw new Error('The source image exceeds the pixel budget')
      const digest = new Uint8Array(
        await crypto.subtle.digest('SHA-256', new Uint8Array(bytes).buffer),
      )
      const sha256 = Array.from(digest, (value) => value.toString(16).padStart(2, '0')).join('')
      const resourceDigest = Array.from(
        new Uint8Array(
          await crypto.subtle.digest(
            'SHA-256',
            new TextEncoder().encode(
              JSON.stringify([
                binding.documentId,
                revision,
                candidate.id,
                candidate.usage ?? 'picture',
                sha256,
              ]),
            ),
          ),
        ),
        (value) => value.toString(16).padStart(2, '0'),
      ).join('')
      totalOriginalBytes += bytes.byteLength
      assets.push({
        ...metadata,
        resourceId: `source-asset:${resourceDigest.slice(0, 48)}`,
        sha256,
        byteLength: bytes.byteLength,
        bytesBase64: base64(bytes),
        semanticSource: {
          documentKind: 'docs',
          documentId: binding.documentId,
          revision,
          elementId: candidate.id,
          usage: candidate.usage ?? 'picture',
          kind: 'unknown',
        },
        cropSource: {
          fit: 'preserve',
          framePt: {
            x: (candidate.x ?? 0) * 0.75,
            y: (candidate.y ?? 0) * 0.75,
            width: (candidate.width ?? metadata.width) * 0.75,
            height: (candidate.height ?? metadata.height) * 0.75,
          },
          rotationDegrees: candidate.rotation ?? 0,
          flipH: !!candidate.flipH,
          flipV: !!candidate.flipV,
          ...(candidate.crop ? { srcRect: candidate.crop } : {}),
          ...(candidate.fillRect ? { fillRect: candidate.fillRect } : {}),
        },
      })
    } catch (error) {
      omissions.push({
        elementId: candidate.id,
        usage: candidate.usage ?? 'picture',
        code: 'SOURCE_ASSET_UNAVAILABLE',
        message:
          error instanceof Error ? error.message : 'Original document image could not be captured',
      })
    }
  }
  return {
    assets,
    assetCoverage: {
      complete: omissions.length === 0,
      discovered: candidates.length,
      captured: assets.length,
      totalOriginalBytes,
      omissions,
    },
  }
}
