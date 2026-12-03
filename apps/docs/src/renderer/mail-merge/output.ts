import { mergeOutputFileName, type MergeRecord } from '@neuprose/docx-engine'
import type { MergeOutputMode } from '../../shared/ipc'
import { buildDocBytes, type FileActionContext } from '../file-actions'
import type { PmNode } from '../editor/convert'
import { mergeAllRecords, substituteMergeFields } from './template'
import { cellContentOf, labelSheetDoc, layoutSection, type MergePageLayout } from './layout'

export interface MailMergeRequest {

  mode: MergeOutputMode

  records: readonly MergeRecord[]

  fields: readonly string[]

  namePattern: string

  layout?: MergePageLayout
}

export interface MailMergeFile {

  name: string

  bytes: Uint8Array
}

export interface MailMergeResponse {
  ok: boolean

  count?: number

  path?: string

  folder?: string

  canceled?: boolean
  error?: string
}

export async function buildMailMergeFiles(
  ctx: FileActionContext,
  request: MailMergeRequest,
): Promise<MailMergeFile[]> {
  const editor = ctx.editor
  if (!editor || request.records.length === 0) return []
  const template = editor.getJSON() as PmNode
  if (request.mode === 'labels' || request.mode === 'envelopes') {
    if (!request.layout) return []

    const layoutCtx: FileActionContext = {
      ...ctx,
      section: layoutSection(request.layout, ctx.section),
      sectionDirty: true,
    }
    if (request.mode === 'labels') {
      const cells = request.records.map((record) =>
        cellContentOf(substituteMergeFields(template, record)),
      )
      const bytes = await buildDocBytes(layoutCtx, labelSheetDoc(cells, request.layout))
      if (!bytes) return []
      return [{ name: mergedDocumentName(ctx), bytes }]
    }
    const files: MailMergeFile[] = []
    for (const record of request.records) {
      const bytes = await buildDocBytes(layoutCtx, substituteMergeFields(template, record))
      if (!bytes) continue
      files.push({
        name: `${mergeOutputFileName(request.namePattern, record, request.fields)}.docx`,
        bytes,
      })
    }
    return files
  }
  if (request.mode === 'perRecord') {
    const files: MailMergeFile[] = []
    for (const record of request.records) {
      const bytes = await buildDocBytes(ctx, substituteMergeFields(template, record))
      if (!bytes) continue
      files.push({
        name: `${mergeOutputFileName(request.namePattern, record, request.fields)}.docx`,
        bytes,
      })
    }
    return files
  }
  const bytes = await buildDocBytes(ctx, mergeAllRecords(template, request.records))
  if (!bytes) return []
  return [{ name: mergedDocumentName(ctx), bytes }]
}

function mergedDocumentName(ctx: FileActionContext): string {
  const base = (ctx.doc?.fileName ?? 'document').replace(/\.docx$/i, '')
  return `${mergeOutputFileName(base, {}, [])}-merged.docx`
}
