import { realpathSync } from 'node:fs'
import { resolve } from 'node:path'
import { z } from 'zod'
import type { OpenDocumentTab, TabKind } from '../../../shared/tabs-api'
import type { McpToolDefinition } from '../mcp-server'
import { formatFamily, familyLabel, type EditorFamily } from './formats'
import { sanitizeFileBase, uniquePathIn } from './document-tools'

const FAMILY_BY_KIND: Partial<Record<Exclude<TabKind, 'home'>, EditorFamily>> = {
  docs: 'docx',
  sheets: 'xlsx',
  slides: 'pptx',
  markdown: 'md',
  pdf: 'pdf',
}

const READABLE_KINDS: ReadonlySet<TabKind> = new Set<TabKind>([
  'docs',
  'sheets',
  'slides',
  'markdown',
])

export interface OpenDocumentsControl {

  list: () => Promise<OpenDocumentTab[]>

  read: (tab: OpenDocumentTab) => Promise<unknown>

  close: (
    tab: OpenDocumentTab,
    options: { unsaved: 'save' | 'discard' },
  ) => Promise<{ savedPath?: string }>

  save: (tab: OpenDocumentTab) => Promise<{ savedPath: string }>
}

export interface OpenDocumentsDeps {
  control?: OpenDocumentsControl

  defaultSaveDir: () => string
}

function extensionFor(family: EditorFamily): string {
  const primary = formatFamily(family).editorSave[0]
  if (!primary) throw new Error(`family "${family}" has no save format`)
  return `.${primary}`
}

export function resolveOpenDocument(
  documents: readonly OpenDocumentTab[],
  target: string,
): OpenDocumentTab | undefined {
  const byId = documents.find((doc) => doc.id === target)
  if (byId) return byId
  const wanted = normalizePath(target)
  return documents.find(
    (doc) => doc.filePath !== undefined && normalizePath(doc.filePath) === wanted,
  )
}

function normalizePath(value: string): string {
  let resolved = resolve(value)
  try {
    resolved = realpathSync.native(resolved)
  } catch {

  }
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved
}

export function resolveOpenDocumentOfFamily(
  documents: readonly OpenDocumentTab[],
  target: string,
  family: EditorFamily,
): OpenDocumentTab {
  const doc = resolveOpenDocument(documents, target)
  if (!doc) throw noMatch(target, documents)
  const actual = FAMILY_BY_KIND[doc.kind]
  if (!actual) throw new Error(`"${doc.title}" is a LaTeX project and is not available through this tool`)
  if (actual !== family) {
    throw new Error(
      `"${doc.title}" is a ${familyLabel(actual)}, but this tool edits ${familyLabel(family)} documents`,
    )
  }
  return doc
}

function noMatch(target: string, documents: readonly OpenDocumentTab[]): Error {
  if (documents.length === 0) {
    return new Error(`no document is open in Neuprose, so "${target}" cannot be resolved`)
  }
  const listing = documents
    .map((doc) => `  ${doc.id}  ${doc.filePath ?? '(never saved)'}  — ${typeLabel(doc)}`)
    .join('\n')
  return new Error(`no open document matches "${target}". Currently open:\n${listing}`)
}

function typeLabel(doc: OpenDocumentTab): string {
  const family = FAMILY_BY_KIND[doc.kind]
  return family ? familyLabel(family) : 'LaTeX project'
}

function describeDocument(doc: OpenDocumentTab): Record<string, unknown> {
  return {
    id: doc.id,
    type: typeLabel(doc),
    kind: doc.kind,
    title: doc.title,
    path: doc.filePath ?? null,
    saved: doc.filePath !== undefined,
    dirty: doc.dirty,
    active: doc.active,
  }
}

export function closeSavePath(doc: OpenDocumentTab, defaultSaveDir: () => string): string {
  if (doc.kind === 'latex') throw new Error('LaTeX projects are not available through this tool')
  if (doc.filePath) return doc.filePath
  const family = FAMILY_BY_KIND[doc.kind]
  if (!family) throw new Error('Unsupported document kind')
  const name = `${sanitizeFileBase(doc.title)}${extensionFor(family)}`
  return uniquePathIn(defaultSaveDir(), name)
}

export function createOpenDocumentTools(deps: OpenDocumentsDeps): McpToolDefinition[] {
  const control = deps.control

  return [
    {
      name: 'open_documents',
      description:
        'Work with the documents the user currently has open in Neuprose tabs — not just the ' +
        'one a session opened. Actions: "list" (no target) returns every open document with its ' +
        'id, type, path, title, whether it has ever been saved, and whether it has unsaved ' +
        'changes; "read" returns one document\'s live content including unsaved edits; "save" ' +
        "writes that live content back to the document's own file (or a fresh file in the " +
        'default save folder when it has never been saved) and leaves the tab open; "close" ' +
        'closes one, saving it first by default (pass unsaved:"discard" to drop the changes). ' +
        'Both "save" and "close" write over the document\'s own file when it has a path — they ' +
        'do not stop to ask, so the saved file replaces whatever was on disk. ' +
        'Identify a document by its path, or by the id from "list" when it has never been saved. ' +
        'To *edit* one of these documents, pass its id (or path) as the `document` argument of the ' +
        'family content tools (insert_content / apply_ops / apply_sheet_ops / apply_slide_ops): no ' +
        'session is needed, and the UI switches to that tab so the user sees the change land. ' +
        'PDF tabs are listed and can be closed, but this tool does not read or save them: the ' +
        'pdf app is a viewer, so an open PDF has no live editable content. Read a PDF with ' +
        'read_pdf; it cannot be written back. Closing one just ' +
        'drops the tab — a PDF with unsaved annotations (its only unsaved state) must be closed ' +
        'with unsaved:"discard".',
      inputSchema: {
        action: z.enum(['list', 'read', 'save', 'close']).describe('what to do'),
        target: z
          .string()
          .optional()
          .describe('path or tab id of the document; required for "read" and "close"'),
        unsaved: z
          .enum(['save', 'discard'])
          .optional()
          .describe('"close" only: save before closing (default), or discard the changes'),
      },
      handler: async (args) => {
        if (!control) {
          throw new Error('Neuprose is not running, so its open documents are unreachable')
        }
        const action = String(args.action ?? '')
        if (action === 'list') {
          const documents = await control.list()
          return { documents: documents.map(describeDocument) }
        }

        const target = typeof args.target === 'string' ? args.target.trim() : ''
        if (!target) throw new Error(`"${action}" needs a target (a path, or an id from "list")`)

        const documents = await control.list()
        const doc = resolveOpenDocument(documents, target)
        if (!doc) throw noMatch(target, documents)
        if (doc.kind === 'latex') throw new Error('LaTeX projects are not available through this tool')

        if (action === 'read') {
          if (!READABLE_KINDS.has(doc.kind)) {
            throw new Error(
              `"${doc.title}" is a PDF: the pdf app is a viewer, so this tool cannot read it — ` +
                'read_pdf returns its text',
            )
          }
          return {
            id: doc.id,
            type: typeLabel(doc),
            kind: doc.kind,
            title: doc.title,
            path: doc.filePath ?? null,
            dirty: doc.dirty,
            content: await control.read(doc),
          }
        }

        if (action === 'save') {
          if (doc.kind === 'pdf') {
            throw new Error(
              `"${doc.title}" is a PDF: the pdf app is a viewer, so an open PDF has nothing ` +
                'to save through this tool',
            )
          }
          const { savedPath } = await control.save(doc)
          return {
            saved: true,
            id: doc.id,
            type: typeLabel(doc),
            title: doc.title,
            path: doc.filePath ?? null,
            savedTo: savedPath,
          }
        }

        if (action === 'close') {
          const unsaved = args.unsaved === 'discard' ? 'discard' : 'save'
          const { savedPath } = await control.close(doc, { unsaved })
          return {
            closed: true,
            id: doc.id,
            type: typeLabel(doc),
            title: doc.title,
            path: doc.filePath ?? null,
            ...(savedPath ? { savedTo: savedPath } : {}),
            ...(unsaved === 'discard' && doc.dirty ? { discardedUnsavedChanges: true } : {}),
          }
        }

        throw new Error(`unknown action "${action}" — use "list", "read", "save" or "close"`)
      },
    },
  ]
}
