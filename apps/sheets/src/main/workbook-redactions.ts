import { z } from 'zod'

import {
  REDACTION_PART_PATH,
  parseRedactionNameMirror,
  parseRedactionPart,
  type SheetRedactionState,
} from '@neuprose/xlsx-gateway/gateway/xlsx-redaction'
import { parseSheetElements } from '@neuprose/xlsx-gateway/gateway/xlsx-sheets'
import {
  readArchiveEntryText,
  type ArchiveClient,
} from '@neuprose/xlsx-gateway/gateway/xlsx-package-io'

export const manifestNamesSchema = z.object({ entries: z.array(z.object({ name: z.string() })) })

const WORKBOOK_PART_PATH = 'xl/workbook.xml'

export type RedactionPartRead =
  | { readonly status: 'absent' }
  | {
      readonly status: 'ok'
      readonly states: readonly SheetRedactionState[]
      readonly source: 'part' | 'mirror'
    }
  | { readonly status: 'unreadable'; readonly error: string }

function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}

export async function readWorkbookRedactionPart(
  client: ArchiveClient,
  snapshotPath: string,
): Promise<RedactionPartRead> {
  const manifest = manifestNamesSchema.parse(await client.archiveManifest(snapshotPath))
  if (manifest.entries.some((entry) => entry.name === REDACTION_PART_PATH)) {
    try {
      const text = await readArchiveEntryText(client, snapshotPath, REDACTION_PART_PATH)
      return { status: 'ok', states: parseRedactionPart(text), source: 'part' }
    } catch (error) {

      const fromMirror = await readRedactionNameMirror(client, snapshotPath)
      if (fromMirror.status === 'ok') return fromMirror
      return { status: 'unreadable', error: messageOf(error) }
    }
  }
  return readRedactionNameMirror(client, snapshotPath)
}

async function readRedactionNameMirror(
  client: ArchiveClient,
  snapshotPath: string,
): Promise<RedactionPartRead> {
  try {
    const workbookXml = await readArchiveEntryText(client, snapshotPath, WORKBOOK_PART_PATH)

    const states = parseRedactionNameMirror(
      workbookXml,
      parseSheetElements(workbookXml).map((sheet) => sheet.name),
    )
    return states.length === 0 ? { status: 'absent' } : { status: 'ok', states, source: 'mirror' }
  } catch (error) {
    return { status: 'unreadable', error: messageOf(error) }
  }
}
