import type { Editor } from '@tiptap/core'
import type { AgentWorkspaceBinding } from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import {
  inspectSourceImage,
  SourceAssetError,
} from '@neuprose/pipelines/slides/source-image-metadata'
import type {
  SourceAssetCoverage,
  SourceAssetOmission,
  SourceAssetSnapshot,
} from '../../../../../packages/pipelines/src/slides/source-assets'
import { decodeImageDataUrl } from '../export/exportImage'
import { REDACT_MARK } from '../editor/redact'

const MAX_IMAGE_BYTES = 16 * 1024 * 1024
const MAX_TOTAL_BYTES = 64 * 1024 * 1024
const MAX_IMAGES = 500

export async function getMarkdownSourceAssets(
  editor: Editor,
  binding: AgentWorkspaceBinding,
  revision: string,
): Promise<{ assets: SourceAssetSnapshot[]; assetCoverage: SourceAssetCoverage }> {
  const candidates: Array<{
    id: string
    src: string
    width?: number
    height?: number
    label?: string
  }> = []
  editor.state.doc.descendants((node, position) => {
    if (node.marks.some((mark) => mark.type.name === REDACT_MARK) || node.attrs.redact) return false
    if (node.type.name !== 'image') return true
    candidates.push({
      id: `image:${position}`,
      src: String(node.attrs.src ?? ''),
      width: dimension(node.attrs.width),
      height: dimension(node.attrs.height),
      label: typeof node.attrs.alt === 'string' ? node.attrs.alt : undefined,
    })
    return false
  })
  const assets: SourceAssetSnapshot[] = [],
    omissions: SourceAssetOmission[] = []
  let totalOriginalBytes = 0
  for (const candidate of candidates) {
    try {
      if (assets.length >= MAX_IMAGES)
        throw new Error('The source contains more images than the capture limit')

      if (candidate.src.length > Math.ceil(MAX_IMAGE_BYTES / 3) * 4 + 4096)
        throw new Error('The authored image exceeds the source byte limit')
      const data =
        decodeImageDataUrl(candidate.src) ?? (await window.markdownApi.readImage(candidate.src))
      if (!data || data.base64.length > Math.ceil(MAX_IMAGE_BYTES / 3) * 4 + 4096)
        throw new Error(
          'Original Markdown image bytes are unavailable or exceed the source byte limit',
        )
      const binary = atob(data.base64.replace(/\s/g, ''))
      const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0))
      if (
        bytes.byteLength > MAX_IMAGE_BYTES ||
        totalOriginalBytes + bytes.byteLength > MAX_TOTAL_BYTES
      )
        throw new Error('Original Markdown images exceed the source byte limit')
      const metadata = inspectSourceImage(bytes)
      if (metadata.width * metadata.height > 40_000_000)
        throw new Error('The source image exceeds the pixel budget')
      if (metadata.mime !== data.mime)
        throw new Error('The original image signature does not match the declared MIME type')
      const sha256 = Array.from(
        new Uint8Array(await crypto.subtle.digest('SHA-256', bytes.buffer)),
        (value) => value.toString(16).padStart(2, '0'),
      ).join('')
      const resourceDigest = Array.from(
        new Uint8Array(
          await crypto.subtle.digest(
            'SHA-256',
            new TextEncoder().encode(
              JSON.stringify([binding.documentId, revision, candidate.id, sha256]),
            ),
          ),
        ),
        (value) => value.toString(16).padStart(2, '0'),
      ).join('')
      totalOriginalBytes += bytes.byteLength
      const frameWidth =
        candidate.width ??
        (candidate.height ? (metadata.width * candidate.height) / metadata.height : metadata.width)
      const frameHeight =
        candidate.height ??
        (candidate.width ? (metadata.height * candidate.width) / metadata.width : metadata.height)
      assets.push({
        ...metadata,
        resourceId: `source-asset:${resourceDigest.slice(0, 48)}`,
        sha256,
        byteLength: bytes.byteLength,
        bytesBase64: data.base64.replace(/\s/g, ''),
        semanticSource: {
          documentKind: 'markdown',
          documentId: binding.documentId,
          revision,
          elementId: candidate.id,
          usage: 'picture',
          kind: 'unknown',
          ...(candidate.label ? { label: candidate.label.slice(0, 500) } : {}),
        },
        cropSource: {
          fit: 'preserve',
          framePt: { x: 0, y: 0, width: frameWidth * 0.75, height: frameHeight * 0.75 },
          rotationDegrees: 0,
          flipH: false,
          flipV: false,
        },
      })
    } catch (error) {

      omissions.push({
        elementId: candidate.id,
        usage: 'picture',
        code: error instanceof SourceAssetError ? error.code : 'SOURCE_ASSET_UNAVAILABLE',
        message:
          error instanceof SourceAssetError
            ? error.message
            : 'Original Markdown image bytes could not be captured within the supported format and resource limits',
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

function dimension(value: unknown): number | undefined {
  const result =
    typeof value === 'number'
      ? value
      : typeof value === 'string' && /^\d+(?:\.\d+)?$/.test(value)
        ? Number(value)
        : NaN
  return Number.isFinite(result) && result > 0 && result <= 100000 ? result : undefined
}
