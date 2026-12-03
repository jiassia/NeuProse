import type { WebContents } from 'electron'
import type { OpenDocumentTab } from '../../shared/tabs-api'
import type { OpenDocumentsControl } from './tools/open-documents-tools'
import { closeSavePath, resolveOpenDocumentOfFamily } from './tools/open-documents-tools'
import type { DocsControl } from './tools/document-tools'
import type { SlidesControl } from './tools/slides-tools'
import type { SheetsControl } from './tools/sheets-tools'
import type { EditorFamily } from './tools/formats'

export interface OpenDocumentsBridgeDeps {

  list: () => Promise<OpenDocumentTab[]>

  webContentsFor: (tabId: string) => WebContents | undefined

  closeTab: (tabId: string) => boolean

  defaultSaveDir: () => string
  docs?: DocsControl
  sheets?: SheetsControl
  slides?: SlidesControl

  slidesDiscard?: (contents: WebContents) => void

  markdown?: {
    read: (contents: WebContents) => Promise<string>
    save: (contents: WebContents, filePath: string) => Promise<void>

    discard: (contents: WebContents) => Promise<void>
  }
}

function requireContents(tab: OpenDocumentTab, deps: OpenDocumentsBridgeDeps): WebContents {
  const contents = deps.webContentsFor(tab.id)
  if (!contents || contents.isDestroyed()) {
    throw new Error(`"${tab.title}" is no longer open`)
  }
  return contents
}

export interface OpenTargetDeps {
  list: () => Promise<OpenDocumentTab[]>
  webContentsFor: (tabId: string) => WebContents | undefined

  activate?: (tabId: string) => void

  revealWindow?: (tabId: string) => void
}

export function createOpenTargetResolver(
  deps: OpenTargetDeps,
): (target: string, family: EditorFamily, options?: { focus?: boolean }) => Promise<number> {
  return async (target, family, options) => {
    const documents = await deps.list()
    const doc = resolveOpenDocumentOfFamily(documents, target, family)
    const contents = deps.webContentsFor(doc.id)
    if (!contents || contents.isDestroyed()) {
      throw new Error(`"${doc.title}" is no longer open`)
    }
    if (options?.focus && !doc.active) {

      try {
        deps.activate?.(doc.id)
        deps.revealWindow?.(doc.id)
      } catch (error) {
        console.warn('[mcp] could not bring the target document into view:', error)
      }
    }
    return contents.id
  }
}

export function createOpenDocumentsControl(deps: OpenDocumentsBridgeDeps): OpenDocumentsControl {

  const saveTo = async (tab: OpenDocumentTab, filePath: string): Promise<void> => {
    switch (tab.kind) {
      case 'docs': {
        if (!deps.docs) throw new Error('the Word editor is unavailable in this build')
        const wcId = requireContents(tab, deps).id
        await deps.docs.runCommand(wcId, 'save_document', { path: filePath, overwrite: true })
        return
      }
      case 'sheets': {
        if (!deps.sheets) throw new Error('the spreadsheet editor is unavailable in this build')
        const wcId = requireContents(tab, deps).id
        await deps.sheets.runCommand(wcId, 'save_sheet', { path: filePath, overwrite: true })
        return
      }
      case 'slides': {
        if (!deps.slides) throw new Error('the presentation editor is unavailable in this build')
        const wcId = requireContents(tab, deps).id
        await deps.slides.saveDeck(wcId, filePath, true)
        return
      }
      case 'markdown': {
        if (!deps.markdown) throw new Error('the Markdown editor is unavailable in this build')
        await deps.markdown.save(requireContents(tab, deps), filePath)
        return
      }
      case 'pdf':
        throw new Error('a PDF cannot be saved through this tool: the pdf app is a viewer')
      default:
        throw new Error(`cannot save a ${tab.kind} tab`)
    }
  }

  const readDocument = async (tab: OpenDocumentTab): Promise<unknown> => {
    switch (tab.kind) {
      case 'docs': {
        if (!deps.docs) throw new Error('the Word editor is unavailable in this build')
        return deps.docs.runCommand(requireContents(tab, deps).id, 'read_document', {})
      }
      case 'sheets': {
        if (!deps.sheets) throw new Error('the spreadsheet editor is unavailable in this build')
        return deps.sheets.runCommand(requireContents(tab, deps).id, 'read_sheet', {})
      }
      case 'slides': {
        if (!deps.slides) throw new Error('the presentation editor is unavailable in this build')
        return deps.slides.readDeck(requireContents(tab, deps).id)
      }
      case 'markdown':
        if (!deps.markdown) throw new Error('the Markdown editor is unavailable in this build')
        return deps.markdown.read(requireContents(tab, deps))
      default:
        throw new Error(`cannot read a ${tab.kind} tab`)
    }
  }

  const discardStagedAssets = async (tab: OpenDocumentTab): Promise<void> => {
    if (tab.kind === 'markdown' && deps.markdown && tab.filePath) {
      await deps.markdown.discard(requireContents(tab, deps)).catch((error) => {
        console.warn('[mcp] markdown discard cleanup incomplete:', error)
      })
    } else if (tab.kind === 'slides' && deps.slidesDiscard) {

      deps.slidesDiscard(requireContents(tab, deps))
    }
  }

  return {
    list: deps.list,

    read: readDocument,

    save: async (tab) => {

      const live = (await deps.list()).find((doc) => doc.id === tab.id)
      if (!live) throw new Error(`"${tab.title}" is already closed`)
      const savedPath = closeSavePath(live, deps.defaultSaveDir)
      await saveTo(live, savedPath)
      return { savedPath }
    },

    close: async (tab, { unsaved }) => {

      const live = (await deps.list()).find((doc) => doc.id === tab.id)
      if (!live) throw new Error(`"${tab.title}" is already closed`)
      if (live.kind === 'latex') throw new Error('LaTeX projects are not available through this tool')
      let savedPath: string | undefined
      if (live.kind === 'pdf') {

        if (unsaved === 'save' && live.dirty) {
          throw new Error(
            `"${live.title}" has unsaved changes, and a PDF cannot be saved through this tool: ` +
              'close it with unsaved:"discard" to drop them, or save it in Neuprose first',
          )
        }
      } else if (unsaved === 'save' && live.dirty) {
        savedPath = closeSavePath(live, deps.defaultSaveDir)
        await saveTo(live, savedPath)
      } else if (unsaved === 'discard') {
        await discardStagedAssets(live)
      }
      if (!deps.closeTab(live.id)) {
        throw new Error(
          `"${live.title}" could not be closed: it is already closed or waiting on a prompt`,
        )
      }
      return savedPath ? { savedPath } : {}
    },
  }
}
