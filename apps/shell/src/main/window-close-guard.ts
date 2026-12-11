import { app, type BrowserWindow } from 'electron'

import { docsQueryDirty, requestDocsClose } from '../../../docs/src/main/docs-main'
import { requestSheetsClose } from '../../../sheets/src/main/sheets-main'
import { requestSlidesClose } from '../../../slides/src/main/slides-main'
import { requestPdfClose } from '../../../pdf/src/main/pdf-main'
import { requestMarkdownClose } from '../../../markdown/src/main/markdown-main'
import { requestLatexClose } from '../../../latex/src/main/latex-main'
import type { TabManager } from './tab-manager'
import { finishSettingsOverlayClose } from './settings-overlay'

import { createQuitCoordinator } from '../../../../packages/electron-utils/src/confirmed-quit'

let coordinator: ReturnType<typeof createQuitCoordinator> | undefined
let onConfirmedQuit: (() => void) | undefined
export function setShellConfirmedQuitListener(listener: () => void): void { onConfirmedQuit = listener }
export function shellQuitTracker() {
  const guard = coordinator ??= createQuitCoordinator(app, () => onConfirmedQuit?.())
  return (win: BrowserWindow, confirm: () => Promise<boolean>, close?: () => void) =>
    guard(win, confirm, close, () => finishSettingsOverlayClose(win))
}

export function installShellCloseGuard(win: BrowserWindow, manager: TabManager, guard = shellQuitTracker()): void {
  guard(win, async () => {
    const dirtySheets = manager.dirtySheetsTabs()
    const dirtyPdf = manager.dirtyPdfTabs()
    const dirtyMarkdown = manager.dirtyMarkdownTabs()
    const latexTabs = manager.latexTabs()
    const dirtySlides = manager.dirtySlidesTabs()
    const docsTabs = manager.docsTabs()

    for (const tab of dirtySheets) {
      manager.activateTab(tab.id)
      if (!(await requestSheetsClose(tab.webContents, win))) return false
    }
    for (const tab of dirtyPdf) {
      manager.activateTab(tab.id)
      if (!(await requestPdfClose(tab.webContents, win))) return false
    }
    for (const tab of dirtyMarkdown) {
      manager.activateTab(tab.id)
      if (!(await requestMarkdownClose(tab.webContents, win))) return false
    }
    for (const tab of latexTabs) {
      manager.activateTab(tab.id)
      if (!(await requestLatexClose(tab.webContents, win))) return false
    }
    for (const tab of dirtySlides) {
      manager.activateTab(tab.id)
      if (!(await requestSlidesClose(tab.webContents, win))) return false
    }
    for (const tab of docsTabs) {
      if (!(await docsQueryDirty(tab.webContents))) continue
      manager.activateTab(tab.id)
      if (!(await requestDocsClose(tab.webContents, win))) return false
    }
    return true
  })
}
