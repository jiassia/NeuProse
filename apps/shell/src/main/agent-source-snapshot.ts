import type { WebContents } from 'electron'
import type { ConversationScope } from '../../../../packages/agent-runtime/src/types'
import {
  agentWorkspaceBinding,
  callAgentWorkspace,
} from '../../../../packages/electron-utils/src/agent-workspace-main'
import type { PresentationSourceSnapshot } from './agent-presentation-service'
import { deriveDocsSourceDatasets } from './agent-docs-source-datasets'
import {
  freezeSourceAsset,
  type SourceAssetSnapshot,
  type SourceAssetCoverage,
} from '@neuprose/pipelines/slides'

/** Address the visible page in the open editor, where page order and text can differ from disk. */
export async function readAgentPdfPage(scope: ConversationScope, wc: WebContents, page: number) {
  const binding = agentWorkspaceBinding(wc)
  if (binding?.kind !== 'pdf' || binding.documentId !== scope.documentId || binding.workspaceId !== scope.workspaceId)
    throw new Error('CAPABILITY_DENIED: PDF source authority binding is unavailable')
  const result = await callAgentWorkspace(wc, 'read', {
    tool: 'pdf_read_pages', input: { start: page, end: page },
  })
  const current = agentWorkspaceBinding(wc)
  if (current?.hostEpoch !== binding.hostEpoch || current.documentId !== binding.documentId || current.workspaceId !== binding.workspaceId)
    throw new Error('REVISION_CONFLICT: PDF source binding changed during reading')
  const pages = (result.value as { pages?: Array<{
    page: number; text: string; complete: boolean; unavailableReasons?: string[]
    textOrigin: string; insertedText: Array<{ text: string }>
  }> } | undefined)?.pages
  const entry = pages?.[0]
  if (pages?.length !== 1 || entry?.page !== page || typeof entry.text !== 'string' || !Array.isArray(entry.insertedText))
    throw new Error('CAPABILITY_UNSUPPORTED: PDF editor did not provide the requested page')
  if (!entry.complete)
    throw new Error('CAPABILITY_UNSUPPORTED: ' + (entry.unavailableReasons?.join(' ') || 'Incomplete PDF page'))
  return { text: [entry.text, ...entry.insertedText.map(insert => insert.text)].filter(Boolean).join('\n'), revision: result.revision, textOrigin: entry.textOrigin }
}

export async function readAgentSourceSnapshot(
  scope: ConversationScope,
  resolve: (scope: ConversationScope) => { webContents: WebContents; title: string },
): Promise<PresentationSourceSnapshot> {
  const target = resolve(scope)
  const binding = agentWorkspaceBinding(target.webContents)
  if (
    !binding ||
    binding.documentId !== scope.documentId ||
    binding.workspaceId !== scope.workspaceId
  )
    throw new Error('CAPABILITY_DENIED: source authority binding is unavailable')
  let cursor: string | undefined,
    revision: string | undefined,
    offset = 0,
    totalLength: number | undefined
  const chunks: string[] = [],
    seen = new Set<string>()
  let datasets: PresentationSourceSnapshot['datasets'], requiredTexts: string[] | undefined
  let assets: readonly SourceAssetSnapshot[] | undefined
  let assetCoverage: SourceAssetCoverage | undefined
  for (let pageIndex = 0; pageIndex < 1024; pageIndex++) {
    const response = await callAgentWorkspace(target.webContents, 'read', {
      tool: 'office_source_read',
      input: { ...(cursor ? { cursor } : {}), limit: 32000 },
    })
    if (revision !== undefined && response.revision !== revision)
      throw new Error('REVISION_CONFLICT: source changed during snapshot capture')
    revision = response.revision
    const page = response.value as {
      text?: unknown
      offset?: unknown
      totalLength?: unknown
      unit?: unknown
      complete?: unknown
      coverage?: { omitted?: unknown }
      nextCursor?: unknown
      datasets?: PresentationSourceSnapshot['datasets']
      requiredTexts?: string[]
      assets?: unknown
      assetCoverage?: unknown
    }
    if (
      !page ||
      typeof page.text !== 'string' ||
      page.unit !== 'utf16' ||
      page.offset !== offset ||
      !Number.isSafeInteger(page.totalLength) ||
      (page.totalLength as number) < 0 ||
      page.coverage?.omitted !== false
    )
      throw new Error('CAPABILITY_UNSUPPORTED: editor cannot provide complete source text')
    if (totalLength !== undefined && totalLength !== page.totalLength)
      throw new Error('REVISION_CONFLICT: source length changed during capture')
    totalLength = page.totalLength as number
    if (totalLength > 8_000_000)
      throw new Error('PAYLOAD_LIMIT: source snapshot exceeds the task resource budget')
    chunks.push(page.text)
    offset += page.text.length
    if (pageIndex === 0) {
      datasets = page.datasets
      requiredTexts = page.requiredTexts
      if (page.assets !== undefined) {
        if (!Array.isArray(page.assets) || page.assets.length > 500)
          throw new Error('PAYLOAD_LIMIT: source asset count exceeds the task budget')
        let assetBytes = 0
        assets = page.assets.map((value) => {
          const asset = freezeSourceAsset(value as SourceAssetSnapshot, {
            maxBytes: 30 * 1024 * 1024,
            maxPixels: 40_000_000,
          })
          assetBytes += asset.byteLength
          if (assetBytes > 128 * 1024 * 1024)
            throw new Error('PAYLOAD_LIMIT: source assets exceed the task byte budget')
          if (
            asset.semanticSource.documentId !== binding.documentId ||
            asset.semanticSource.revision !== revision ||
            asset.semanticSource.documentKind !== binding.kind
          )
            throw new Error(
              'CAPABILITY_DENIED: source asset provenance does not match the authority snapshot',
            )
          return asset
        })
      }
      if (page.assetCoverage !== undefined) {
        const coverage = page.assetCoverage as SourceAssetCoverage
        if (
          !coverage ||
          typeof coverage !== 'object' ||
          typeof coverage.complete !== 'boolean' ||
          ![coverage.discovered, coverage.captured, coverage.totalOriginalBytes].every(
            (value) => Number.isSafeInteger(value) && value >= 0,
          ) ||
          coverage.captured !== (assets?.length ?? 0) ||
          !Array.isArray(coverage.omissions) ||
          coverage.omissions.length > 500 ||
          coverage.omissions.some(
            (omission) =>
              !omission ||
              !['picture', 'shape-fill', 'background'].includes(omission.usage) ||
              typeof omission.code !== 'string' ||
              omission.code.length > 256 ||
              typeof omission.message !== 'string' ||
              omission.message.length > 2000,
          ) ||
          (coverage.complete &&
            (coverage.discovered !== coverage.captured || coverage.omissions.length > 0))
        )
          throw new Error('INVALID_ARGUMENT: source asset coverage is inconsistent')
        assetCoverage = structuredClone(coverage)
      }
    }
    if (page.complete === true) {
      if (offset !== totalLength || page.nextCursor !== undefined)
        throw new Error('INVALID_ARGUMENT: authority returned inconsistent source completion')
      const text = chunks.join('')
      if (binding.kind === 'docs') {
        const nativeDatasets = deriveDocsSourceDatasets({
          documentId: binding.documentId,
          revision,
          text,
        })
        if (nativeDatasets.length) datasets = [...(datasets ?? []), ...nativeDatasets]
      }
      return {
        binding,
        title: target.title,
        revision,
        text,
        complete: true,
        ...(datasets ? { datasets } : {}),
        ...(requiredTexts ? { requiredTexts } : {}),
        ...(assets ? { assets } : {}),
        ...(assetCoverage ? { assetCoverage } : {}),
      }
    }
    if (
      typeof page.nextCursor !== 'string' ||
      !page.nextCursor ||
      seen.has(page.nextCursor) ||
      !page.text.length
    )
      throw new Error('INVALID_ARGUMENT: authority source pagination did not advance')
    seen.add(page.nextCursor)
    cursor = page.nextCursor
  }
  throw new Error('PAYLOAD_LIMIT: source snapshot page budget exceeded')
}
