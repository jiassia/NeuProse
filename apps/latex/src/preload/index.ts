import { installInlineCompletionBridge } from '../../../../packages/electron-utils/src/inline-completion-preload'
import { contextBridge, ipcRenderer } from 'electron'
import { installDropOpenBridge } from '@neuprose/electron-utils/drop-open'
import { installAgentWorkspaceBridge } from '../../../../packages/electron-utils/src/agent-workspace-preload'
import { LATEX_CHANNELS } from '../shared/ipc'
import type { LatexApi } from '../shared/ipc'

const api: LatexApi = {
  chat: (request) => ipcRenderer.invoke(LATEX_CHANNELS.chat, request),
  cancelChat: (requestId) => ipcRenderer.invoke(LATEX_CHANNELS.cancelChat, requestId),
  getCompletionStatus: () => ipcRenderer.invoke(LATEX_CHANNELS.completionStatus),
  requestCompletion: (request) => ipcRenderer.invoke(LATEX_CHANNELS.completionRequest, request),
  onCompletionProgress: (handler) => {
    const listener = (_event: Electron.IpcRendererEvent, progress: Parameters<typeof handler>[0]) => handler(progress)
    ipcRenderer.on(LATEX_CHANNELS.completionProgress, listener)
    return () => ipcRenderer.removeListener(LATEX_CHANNELS.completionProgress, listener)
  },
  cancelCompletion: (requestId) => ipcRenderer.invoke(LATEX_CHANNELS.completionCancel, requestId),
  compile: (request) => ipcRenderer.invoke(LATEX_CHANNELS.compile, request),
  cancelCompile: () => ipcRenderer.invoke(LATEX_CHANNELS.cancelCompile),
  exportPdf: (buildId) => ipcRenderer.invoke(LATEX_CHANNELS.exportPdf, buildId),
  synctexForward: (request) => ipcRenderer.invoke(LATEX_CHANNELS.synctexForward, request),
  synctexInverse: (request) => ipcRenderer.invoke(LATEX_CHANNELS.synctexInverse, request),
  getCompilerStatus: () => ipcRenderer.invoke(LATEX_CHANNELS.compilerStatus),
  discoverCompiler: () => ipcRenderer.invoke(LATEX_CHANNELS.discoverCompiler),
  prepareCompiler: () => ipcRenderer.invoke(LATEX_CHANNELS.prepareCompiler),
  setupCompiler: () => ipcRenderer.invoke(LATEX_CHANNELS.setupCompiler),
  onCompilerStatusChanged: (handler) => {
    const listener = (_event: Electron.IpcRendererEvent, status: Parameters<typeof handler>[0]) => handler(status)
    ipcRenderer.on(LATEX_CHANNELS.compilerStatusChanged, listener)
    return () => ipcRenderer.removeListener(LATEX_CHANNELS.compilerStatusChanged, listener)
  },
  getAiSettings: () => ipcRenderer.invoke('ai:get-settings'),
  setAiSettings: (settings) => ipcRenderer.invoke('ai:set-settings', settings),
  onAiSettingsChanged: (handler) => {
    const listener = () => handler()
    ipcRenderer.on('ai:settings-changed', listener)
    return () => ipcRenderer.removeListener('ai:settings-changed', listener)
  },
  openAiModelSettings: () => ipcRenderer.invoke('ai:open-model-settings'),
  getAiPanelPrefs: () => ipcRenderer.invoke('app:get-ai-panel-prefs'),
  setAiPanelPrefs: (patch) => ipcRenderer.invoke('app:set-ai-panel-prefs', patch),
  onAiPanelPrefsChanged: (handler) => {
    const listener = (_event: Electron.IpcRendererEvent, prefs: Parameters<typeof handler>[0]) =>
      handler(prefs)
    ipcRenderer.on('app:ai-panel-prefs-changed', listener)
    return () => ipcRenderer.removeListener('app:ai-panel-prefs-changed', listener)
  },
  openSourcePath: (path) => ipcRenderer.invoke('home:open-path', path, 'latex-source-link'),
  getWorkspace: () => ipcRenderer.invoke(LATEX_CHANNELS.workspace),
  openDirectory: (discardChanges) =>
    ipcRenderer.invoke(LATEX_CHANNELS.openDirectory, discardChanges),
  listFiles: () => ipcRenderer.invoke(LATEX_CHANNELS.listFiles),
  createFile: (relativePath, initialText) =>
    ipcRenderer.invoke(LATEX_CHANNELS.createFile, relativePath, initialText),
  createDirectory: (relativePath) => ipcRenderer.invoke(LATEX_CHANNELS.createDirectory, relativePath),
  renameFile: (fileId, newRelativePath) =>
    ipcRenderer.invoke(LATEX_CHANNELS.renameFile, fileId, newRelativePath),
  deleteFile: (fileId) => ipcRenderer.invoke(LATEX_CHANNELS.deleteFile, fileId),
  importAsset: (targetSubdir) => ipcRenderer.invoke(LATEX_CHANNELS.importAsset, targetSubdir),
  importZip: (discardChanges) => ipcRenderer.invoke(LATEX_CHANNELS.importZip, discardChanges),
  exportZip: () => ipcRenderer.invoke(LATEX_CHANNELS.exportZip),
  readFile: (fileId) => ipcRenderer.invoke(LATEX_CHANNELS.readFile, fileId),
  saveFile: (request) => ipcRenderer.invoke(LATEX_CHANNELS.saveFile, request),
  saveCopy: (request) => ipcRenderer.invoke(LATEX_CHANNELS.saveCopy, request),
  setDirty: (value) => ipcRenderer.send(LATEX_CHANNELS.dirtyChanged, value),
  onDirtyQuery: (handler) => {
    const listener = (_event: Electron.IpcRendererEvent, requestId: string) => {
      try {
        ipcRenderer.send(LATEX_CHANNELS.dirtyQueryResult, requestId, handler())
      } catch {
        /* A failed query blocks closing. */
      }
    }
    ipcRenderer.on(LATEX_CHANNELS.dirtyQuery, listener)
    return () => ipcRenderer.removeListener(LATEX_CHANNELS.dirtyQuery, listener)
  },
  onCloseSaveRequest: (handler) => {
    const listener = () => handler()
    ipcRenderer.on(LATEX_CHANNELS.closeSaveRequest, listener)
    return () => ipcRenderer.removeListener(LATEX_CHANNELS.closeSaveRequest, listener)
  },
  sendCloseSaveResult: (ok) => ipcRenderer.send(LATEX_CHANNELS.closeSaveResult, ok),
  onSaveRequest: (handler) => {
    const listener = () => handler()
    ipcRenderer.on(LATEX_CHANNELS.saveRequest, listener)
    return () => ipcRenderer.removeListener(LATEX_CHANNELS.saveRequest, listener)
  },
  getLanguage: () => ipcRenderer.invoke('app:get-language'),
  onLanguageChanged: (handler) => {
    const listener = (_event: Electron.IpcRendererEvent, language: string) => handler(language)
    ipcRenderer.on('app:language-changed', listener)
    return () => ipcRenderer.removeListener('app:language-changed', listener)
  },
  getTheme: () => ipcRenderer.invoke('app:get-theme'),
  onThemeChanged: (handler) => {
    const listener = (_event: Electron.IpcRendererEvent, theme: 'light' | 'dark' | 'system') =>
      handler(theme)
    ipcRenderer.on('app:theme-changed', listener)
    return () => ipcRenderer.removeListener('app:theme-changed', listener)
  },
}

contextBridge.exposeInMainWorld('latexApi', api)
installDropOpenBridge()
installAgentWorkspaceBridge()
installInlineCompletionBridge()
