import { grantInlineCompletion } from '../../../../packages/electron-utils/src/inline-completion-main'
import { publishPdf } from './atomic-pdf'
import { fenceAgentWorkspaceAuthority } from '@neuprose/electron-utils/agent-workspace-main'
import { app, BrowserWindow, WebContentsView, dialog, ipcMain } from 'electron'
import type { IpcMainEvent, IpcMainInvokeEvent, WebContents } from 'electron'
import * as fs from 'node:fs/promises'
import { dirname, basename, isAbsolute, join, relative, sep } from 'node:path'
import { randomUUID } from 'node:crypto'
import { importProjectZip, exportProjectZip } from './project-archive'
import { rendererUrl } from '@neuprose/electron-utils'
import { getUiLang } from '@neuprose/i18n'
import { LATEX_CHANNELS } from '../shared/ipc'
import type { LatexCompilerStatus, LatexSaveRequest, LatexZipResult } from '../shared/ipc'
import { ProjectAuthority } from './project-authority'
import { askLatexModel, validateLatexChatRequest } from './latex-agent'
import { completeText } from '@neuprose/ai-provider'
import { completionError, completionStatus, readCompletionSettings, readCompletionSettingsAsync, runCompletionTest, validateCompletionRequest } from './latex-completion'
import { CompileService } from './build/compile-service'
import { ToolchainManager } from './build/toolchain'
import { CompilerSetup } from './build/compiler-setup'

interface LatexRuntime {
  preloadPath: string
  rendererFile: string
  rendererUrl?: string
  sandboxHelperPath?: string
}

let runtime: LatexRuntime = { preloadPath: '', rendererFile: '' }
const projects = new Map<number, Promise<ProjectAuthority>>()
const latexViews = new Map<number, WebContents>()
const dirty = new Set<number>()
const dirtyVersion = new Map<number, number>()
const busy = new Set<number>()
const chats = new Map<number, { requestId: string; controller: AbortController }>()
const completions = new Map<number, { requestId: string; controller: AbortController }>()
const closeWaiters = new Map<number, (ok: boolean) => void>()
const dirtyQueries = new Map<
  number,
  { requestId: string; finish: (value: boolean | null) => void }
>()
let compiler: CompileService | undefined
let toolchain: ToolchainManager | undefined
let setup: CompilerSetup | undefined
let registered = false

function compilerRuntime(): { compiler: CompileService; toolchain: ToolchainManager; setup: CompilerSetup } | null {
  if (!runtime.sandboxHelperPath || !app) return null
  if (!compiler || !toolchain || !setup) {
    toolchain = new ToolchainManager(join(app.getPath('userData'), 'latex-sandbox'), runtime.sandboxHelperPath)
    compiler = new CompileService(toolchain)
    setup = new CompilerSetup(toolchain, (status) => {
      for (const [id, contents] of latexViews) {
        if (!projects.has(id) || contents.isDestroyed()) continue
        try { contents.send(LATEX_CHANNELS.compilerStatusChanged, status) } catch { /* View closed. */ }
      }
    }, () => compiler?.cancelForToolchainChange())
  }
  return { compiler, toolchain, setup }
}

function invalidateCompilation(ownerId: number): void {
  compiler?.invalidate(ownerId)
}

function unavailableCompiler(): LatexCompilerStatus {
  return process.platform !== 'win32' || process.arch !== 'x64'
    ? { state: 'unsupported', available: false, message: 'Local compilation is available only on Windows x64.' }
    : { state: 'failed', available: false, message: 'The isolated compiler helper is unavailable.' }
}

function abortChat(id: number): void {
  const active = chats.get(id)
  if (active) {
    chats.delete(id)
    active.controller.abort()
  }
}
function abortCompletion(id: number): void {
  const active = completions.get(id)
  if (active) {
    completions.delete(id)
    active.controller.abort()
  }
}
let fileSavedHook: ((wc: WebContents, path: string) => void) | undefined
let dirtyChangedHook: ((wc: WebContents) => void) | undefined
let workspaceChangedHook: ((wc: WebContents, name: string, rootPath: string) => void) | undefined

export function configureLatexRuntime(options: LatexRuntime): void {
  runtime = options
}

export function setLatexFileSavedHook(hook: (wc: WebContents, path: string) => void): void {
  fileSavedHook = hook
}

export function setLatexDirtyChangedHook(hook: (wc: WebContents) => void): void {
  dirtyChangedHook = hook
}

function setDirtyState(wc: WebContents, value: boolean): void {
  const changed = dirty.has(wc.id) !== value
  if (value) dirty.add(wc.id)
  else dirty.delete(wc.id)
  if (changed) {
    try {
      dirtyChangedHook?.(wc)
    } catch (error) {
      console.error('[latex] Dirty hook failed:', error)
    }
  }
}

export function setLatexWorkspaceChangedHook(
  hook: (wc: WebContents, name: string, rootPath: string) => void,
): void {
  workspaceChangedHook = hook
}

export function latexIsDirty(webContentsId: number): boolean {
  return dirty.has(webContentsId)
}

function rendererLocationAllowed(url: string): boolean {
  try {
    const expected = new URL(rendererUrl(runtime.rendererUrl, 'latex'))
    const actual = new URL(url)
    return (
      actual.protocol === expected.protocol &&
      actual.host === expected.host &&
      actual.pathname === expected.pathname
    )
  } catch {
    return false
  }
}

function authorized(event: IpcMainInvokeEvent | IpcMainEvent): Promise<ProjectAuthority> {
  const frame = event.senderFrame
  const project = projects.get(event.sender.id)
  if (event.sender.isDestroyed() || !frame || frame !== event.sender.mainFrame || !project)
    throw new Error('Unauthorized LaTeX frame')
  if (!rendererLocationAllowed(frame.url)) {
    throw new Error('Unauthorized LaTeX origin')
  }
  return project
}

async function withCurrentProject<T>(
  event: IpcMainInvokeEvent,
  action: (project: ProjectAuthority) => Promise<T> | T,
): Promise<T> {
  const binding = projects.get(event.sender.id)
  const project = await authorized(event)
  if (!binding || projects.get(event.sender.id) !== binding)
    throw new Error('Project authorization changed')
  const result = await action(project)
  if (projects.get(event.sender.id) !== binding) throw new Error('Project authorization changed')
  return result
}

function owner(): BrowserWindow | undefined {
  const window = BrowserWindow.getFocusedWindow()
  return window && !window.isDestroyed() ? window : undefined
}

function labels(): {
  save: string
  dontSave: string
  cancel: string
  unsaved: string
  detail: string
  directory: string
  saveTitle: string
} {
  return getUiLang() === 'zh'
    ? {
        save: '保存',
        dontSave: '不保存',
        cancel: '取消',
        unsaved: '项目有未保存的更改。',
        detail: '关闭前是否保存？',
        directory: '选择 LaTeX 项目文件夹',
        saveTitle: '保存 LaTeX 文件',
      }
    : {
        save: 'Save',
        dontSave: "Don't Save",
        cancel: 'Cancel',
        unsaved: 'This project has unsaved changes.',
        detail: 'Save them before closing?',
        directory: 'Choose a LaTeX project folder',
        saveTitle: 'Save LaTeX file',
      }
}

async function chooseSavePath(
  preferredDirectory?: string,
  suggested = 'Untitled.tex',
  newDocument = false,
): Promise<string | null> {
  const options: Electron.SaveDialogOptions = {
    title: labels().saveTitle,
    defaultPath: preferredDirectory ? join(preferredDirectory, suggested) : suggested,
    filters: [
      {
        name: 'LaTeX',
        extensions: newDocument ? ['tex'] : ['tex', 'ltx', 'bib', 'sty', 'cls', 'txt'],
      },
    ],
  }
  const parent = owner()
  const result = parent
    ? await dialog.showSaveDialog(parent, options)
    : await dialog.showSaveDialog(options)
  return result.canceled ? null : (result.filePath ?? null)
}

function checkedSaveRequest(request: unknown): LatexSaveRequest {
  if (!request || typeof request !== 'object') throw new Error('Invalid save request')
  const value = request as Partial<LatexSaveRequest>
  if (
    typeof value.fileId !== 'string' ||
    typeof value.expectedRevision !== 'string' ||
    typeof value.text !== 'string'
  ) {
    throw new Error('Invalid save request')
  }
  if (value.text.length > 10 * 1024 * 1024) throw new Error('Document is too large to save')
  return value as LatexSaveRequest
}

function boundedArgument(value: unknown, limit: number): string {
  if (typeof value !== 'string' || value.length > limit) throw new Error('Invalid LaTeX argument')
  return value
}

async function withProjectOperation<T>(
  event: IpcMainInvokeEvent,
  action: (project: ProjectAuthority, id: number, current: () => boolean) => Promise<T>,
): Promise<T> {
  const id = event.sender.id
  const binding = projects.get(id)
  const project = await authorized(event)
  const current = () => !!binding && projects.get(id) === binding && !event.sender.isDestroyed() &&
    !!event.senderFrame && event.senderFrame === event.sender.mainFrame && rendererLocationAllowed(event.senderFrame.url)
  if (!current() || busy.has(id)) throw new Error('Project operation is in progress')
  const version = project.projectStructureVersion()
  busy.add(id)
  try {
    return await action(project, id, current)
  } finally {
    if (project.projectStructureVersion() !== version) invalidateCompilation(id)
    busy.delete(id)
  }
}

async function stableDirtyState(
  contents: WebContents,
  current: () => boolean,
): Promise<{ dirty: boolean; unchanged: () => boolean } | null> {
  const id = contents.id
  const version = dirtyVersion.get(id) ?? 0
  const unchanged = () => current() && (dirtyVersion.get(id) ?? 0) === version
  const value = await queryDirty(contents)
  return value === null || !unchanged() ? null : { dirty: value, unchanged }
}

async function privateLatexDirectory(name: 'latex-imports' | 'latex-export-staging'): Promise<string> {
  const parent = await fs.realpath(app.getPath('userData'))
  const path = join(parent, name)
  await fs.mkdir(path, { recursive: true, mode: 0o700 })
  const stat = await fs.lstat(path)
  if (!stat.isDirectory() || stat.isSymbolicLink() || await fs.realpath(path) !== path)
    throw new Error('Invalid LaTeX private storage')
  return path
}

function registerProjectFileIpc(): void {
  ipcMain.handle(LATEX_CHANNELS.createFile, (event, path: unknown, text: unknown) =>
    withProjectOperation(event, async (project, _id, current) => {
      const pathArg = boundedArgument(path, 1024)
      const initialText = text === undefined ? undefined : boundedArgument(text, 10 * 1024 * 1024)
      const result = await project.createFile(pathArg, initialText, current)
      return result
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.createDirectory, (event, path: unknown) =>
    withProjectOperation(event, async (project, _id, current) => {
      const result = await project.createDirectory(boundedArgument(path, 1024), current)
      return result
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.renameFile, (event, fileId: unknown, path: unknown) =>
    withProjectOperation(event, async (project, _id, current) => {
      const result = await project.renameFile(boundedArgument(fileId, 128), boundedArgument(path, 1024), current)
      return result
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.deleteFile, (event, fileId: unknown) =>
    withProjectOperation(event, async (project, _id, current) => {
      if (!project.directoryPath()) return { ok: false, reason: 'unsupported-mode' }
      const target = boundedArgument(fileId, 128)
      const state = await stableDirtyState(event.sender, current)
      if (!state || state.dirty)
        return { ok: false, reason: 'failed', message: 'Save changes before deleting project files.' }
      const result = await project.deleteFile(target, state.unchanged)
      return result
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.importAsset, (event, target: unknown) =>
    withProjectOperation(event, async (project, _id, current) => {
      if (!project.directoryPath()) return { ok: false, reason: 'unsupported-mode' }
      const subdir = target === undefined ? '' : boundedArgument(target, 1024)
      const options: Electron.OpenDialogOptions = {
        title: getUiLang() === 'zh' ? '导入项目资源' : 'Import a project asset',
        properties: ['openFile'],
        filters: [{ name: 'LaTeX project assets', extensions: ['png', 'jpg', 'jpeg', 'pdf', 'eps', 'bib', 'tex', 'ltx'] }],
      }
      const parent = owner()
      const selection = parent ? await dialog.showOpenDialog(parent, options) : await dialog.showOpenDialog(options)
      const path = selection.filePaths[0]
      if (selection.canceled || !path || !current()) return { ok: false, reason: 'cancelled' }
      if (!/\.(?:png|jpe?g|pdf|eps|bib|tex|ltx)$/i.test(path)) return { ok: false, reason: 'invalid-path' }
      const result = await project.importAsset(path, subdir, current)
      return result
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.importZip, (event, discardChanges: unknown) =>
    withProjectOperation(event, async (_project, id, current): Promise<LatexZipResult> => {
      if (discardChanges !== undefined && typeof discardChanges !== 'boolean')
        return { ok: false, reason: 'rejected' }
      const state = await stableDirtyState(event.sender, current)
      if (!state || (state.dirty && discardChanges !== true))
        return { ok: false, reason: 'failed', message: 'Save or discard changes before opening a project.' }
      const { unchanged } = state
      const options: Electron.OpenDialogOptions = {
        title: getUiLang() === 'zh' ? '导入 LaTeX 项目 ZIP' : 'Import a LaTeX project ZIP',
        properties: ['openFile'],
        filters: [{ name: 'ZIP', extensions: ['zip'] }],
      }
      const parent = owner()
      const selection = parent ? await dialog.showOpenDialog(parent, options) : await dialog.showOpenDialog(options)
      const path = selection.filePaths[0]
      if (selection.canceled || !path || !unchanged()) return { ok: false, reason: 'cancelled' }
      if (!/\.zip$/i.test(path)) return { ok: false, reason: 'rejected' }
      let extracted: string | undefined
      try {
        extracted = await importProjectZip(path, await privateLatexDirectory('latex-imports'))
        const next = await ProjectAuthority.openDirectory(extracted)
        const latest = unchanged() && await stableDirtyState(event.sender, current)
        if (!latest || latest.dirty !== state.dirty || !unchanged() || !latest.unchanged())
          return { ok: false, reason: 'cancelled' }
        abortChat(id)
        abortCompletion(id)
        invalidateCompilation(id)
        projects.set(id, Promise.resolve(next))
        const workspace = next.workspace()
        const newRoot = next.directoryPath()!
        extracted = undefined
        setDirtyState(event.sender, false)
        try {
          workspaceChangedHook?.(event.sender, workspace.name, newRoot)
        } catch (error) {
          console.error('[latex] Workspace hook failed:', error)
        }
        return { ok: true, workspace }
      } catch {
        return { ok: false, reason: 'rejected' }
      } finally {
        if (extracted) await fs.rm(extracted, { recursive: true, force: true }).catch(() => undefined)
      }
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.exportZip, (event) =>
    withProjectOperation(event, async (project, _id, current): Promise<LatexZipResult> => {
      const root = project.directoryPath()
      if (!root) return { ok: false, reason: 'unsupported-mode' }
      const state = await stableDirtyState(event.sender, current)
      if (!state || state.dirty)
        return { ok: false, reason: 'failed', message: 'Save changes before exporting the project.' }
      const options: Electron.SaveDialogOptions = {
        title: getUiLang() === 'zh' ? '导出项目 ZIP' : 'Export project ZIP',
        defaultPath: `${project.workspace().name}.zip`,
        filters: [{ name: 'ZIP', extensions: ['zip'] }],
      }
      const parent = owner()
      const selection = parent ? await dialog.showSaveDialog(parent, options) : await dialog.showSaveDialog(options)
      if (selection.canceled || !selection.filePath || !state.unchanged()) return { ok: false, reason: 'cancelled' }
      if (!/\.zip$/i.test(selection.filePath)) return { ok: false, reason: 'rejected' }
      let staging: string | undefined
      try {
        const destination = join(await fs.realpath(dirname(selection.filePath)), basename(selection.filePath))
        const rel = relative(root, destination)
        if (!rel || (!isAbsolute(rel) && rel !== '..' && !rel.startsWith(`..${sep}`)))
          return { ok: false, reason: 'rejected' }
        staging = await fs.mkdtemp(join(await privateLatexDirectory('latex-export-staging'), 'project-'))
        await project.materializeSnapshot(staging)
        const latest = state.unchanged() && await stableDirtyState(event.sender, current)
        if (!latest || latest.dirty || !latest.unchanged()) return { ok: false, reason: 'cancelled' }
        await exportProjectZip(staging, destination)
        return { ok: true }
      } catch {
        return { ok: false, reason: 'failed' }
      } finally {
        if (staging) await fs.rm(staging, { recursive: true, force: true }).catch(() => undefined)
      }
    }),
  )
}

export function registerLatexIpc(): void {
  if (registered) return
  registered = true
  registerProjectFileIpc()
  ipcMain.handle(LATEX_CHANNELS.compilerStatus, (event) =>
    withCurrentProject(event, async () => {
      const current = compilerRuntime()
      return current ? current.setup.status() : unavailableCompiler()
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.discoverCompiler, (event) =>
    withCurrentProject(event, async () => {
      const current = compilerRuntime()
      return current ? current.setup.discover() : unavailableCompiler()
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.prepareCompiler, (event) =>
    withCurrentProject(event, async () => {
      const current = compilerRuntime()
      return current ? current.setup.prepareDiscovered() : unavailableCompiler()
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.setupCompiler, async (event) => {
    const binding = projects.get(event.sender.id)
    await authorized(event)
    const current = compilerRuntime()
    if (!current) return unavailableCompiler()
    if (!binding || projects.get(event.sender.id) !== binding) throw new Error('Project authorization changed')
    if (!(await current.toolchain.helperAvailable())) return current.setup.status()
    if (!current.setup.beginChoice()) return current.setup.status()
    try {
      const options: Electron.OpenDialogOptions = {
        title: getUiLang() === 'zh' ? '选择 TeX Live 安装目录' : 'Choose the TeX Live installation folder',
        defaultPath: 'C:\\texlive\\2024',
        properties: ['openDirectory'],
      }
      const parent = owner()
      const result = parent
        ? await dialog.showOpenDialog(parent, options)
        : await dialog.showOpenDialog(options)
      if (result.canceled || !result.filePaths[0]) {
        current.setup.cancelChoice()
        return current.setup.status()
      }
      if (projects.get(event.sender.id) !== binding || event.sender.isDestroyed()) {
        current.setup.cancelChoice()
        return current.setup.status()
      }
      current.setup.select(result.filePaths[0])
      return current.setup.status()
    } catch {
      current.setup.cancelChoice()
      const previous = await current.setup.status()
      return { ...previous, state: 'failed', message: 'Unable to select a TeX Live installation.' }
    }
  })
  ipcMain.handle(LATEX_CHANNELS.compile, async (event, request: unknown) => {
    const binding = projects.get(event.sender.id)
    const project = await authorized(event)
    if (!binding || projects.get(event.sender.id) !== binding) throw new Error('Project authorization changed')
    const current = compilerRuntime()
    if (!current) return { buildId: randomUUID(), status: 'unavailable', diagnostics: [], message: 'The isolated compiler helper is unavailable.' }
    if (busy.has(event.sender.id))
      return { buildId: randomUUID(), status: 'stale', diagnostics: [], message: 'Project operation is in progress.' }
    const result = await current.compiler.compile(event.sender.id, project, request)
    return projects.get(event.sender.id) === binding && !event.sender.isDestroyed()
      ? result
      : { buildId: result.buildId, status: 'cancelled', diagnostics: [] }
  })
  ipcMain.handle(LATEX_CHANNELS.cancelCompile, async (event) => {
    await authorized(event)
    compiler?.cancel(event.sender.id)
  })
  ipcMain.handle(LATEX_CHANNELS.synctexForward, (event, request: unknown) =>
    withCurrentProject(event, async (project) => {
      const current = compilerRuntime()
      return current
        ? current.compiler.synctexForward(event.sender.id, project, request)
        : { status: 'unavailable' }
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.synctexInverse, (event, request: unknown) =>
    withCurrentProject(event, async (project) => {
      const current = compilerRuntime()
      return current
        ? current.compiler.synctexInverse(event.sender.id, project, request)
        : { status: 'unavailable' }
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.exportPdf, async (event, buildId: unknown) => {
    const binding = projects.get(event.sender.id)
    const project = await authorized(event)
    if (!binding || projects.get(event.sender.id) !== binding || typeof buildId !== 'string')
      return 'unavailable'
    const current = compilerRuntime()
    const projectId = project.workspace().projectId
    const pdf = current?.compiler.pdf(event.sender.id, projectId, buildId)
    if (!pdf) return 'unavailable'
    const name = project.workspace().name.replace(/\.[^./\\]+$/, '') || 'document'
    const options: Electron.SaveDialogOptions = {
      title: getUiLang() === 'zh' ? '导出 PDF' : 'Export PDF',
      defaultPath: preferredDirectories.get(event.sender.id)
        ? join(preferredDirectories.get(event.sender.id)!, `${name}.pdf`)
        : `${name}.pdf`,
      filters: [{ name: 'PDF', extensions: ['pdf'] }],
    }
    const parent = owner()
    const result = parent ? await dialog.showSaveDialog(parent, options) : await dialog.showSaveDialog(options)
    if (result.canceled || !result.filePath) return 'cancelled'
    if (projects.get(event.sender.id) !== binding ||
      current?.compiler.pdf(event.sender.id, projectId, buildId) !== pdf) return 'unavailable'
    const saved = await publishPdf(result.filePath, pdf, () => projects.get(event.sender.id) === binding &&
      current?.compiler.pdf(event.sender.id, projectId, buildId) === pdf)
    return saved ? 'saved' : 'unavailable'
  })
  ipcMain.handle(LATEX_CHANNELS.chat, async (event, input: unknown) => {
    const binding = projects.get(event.sender.id)
    await authorized(event)
    const id = event.sender.id
    if (!binding || projects.get(id) !== binding) throw new Error('Project authorization changed')
    const request = validateLatexChatRequest(input)
    if (!request) return { ok: false, error: 'invalid-request' }
    if (chats.has(id)) return { ok: false, error: 'busy' }
    const active = { requestId: request.requestId, controller: new AbortController() }
    chats.set(id, active)
    try {
      return await askLatexModel(request, active.controller.signal)
    } finally {
      if (chats.get(id) === active) chats.delete(id)
    }
  })
  ipcMain.handle(LATEX_CHANNELS.completionStatus, event =>
    withCurrentProject(event, async () => completionStatus(await readCompletionSettingsAsync())))
  ipcMain.handle(LATEX_CHANNELS.completionRequest, async (event, input: unknown) => {
    const binding = projects.get(event.sender.id)
    await authorized(event)
    const id = event.sender.id
    if (!binding || projects.get(id) !== binding) return { ok: false, error: 'stale' }
    const request = validateCompletionRequest(input)
    if (!request) return { ok: false, error: 'invalid-request' }
    const settings = readCompletionSettings()
    const status = completionStatus(settings)
    if (!status.enabled || !status.ready) return { ok: false, error: status.message ?? 'disabled' }
    abortCompletion(id)
    const active = { requestId: request.requestId, controller: new AbortController() }
    completions.set(id, active)
    const timer = setTimeout(() => active.controller.abort(), 60_000)
    try {
      const text = await completeText(settings, request, active.controller.signal, (text) => {
        if (completions.get(id) !== active || projects.get(id) !== binding || event.sender.isDestroyed() ||
            completionStatus(readCompletionSettings()).configKey !== status.configKey) {
          active.controller.abort()
          return
        }
        try {
          event.sender.send(LATEX_CHANNELS.completionProgress, { requestId: request.requestId, configKey: status.configKey, text })
        } catch { active.controller.abort() }
      })
      if (completions.get(id) !== active || projects.get(id) !== binding ||
          completionStatus(readCompletionSettings()).configKey !== status.configKey)
        return { ok: false, error: 'stale' }
      return { ok: true, text, configKey: status.configKey }
    } catch (error) {
      return { ok: false, error: completionError(error, active.controller.signal) }
    } finally {
      clearTimeout(timer)
      if (completions.get(id) === active) completions.delete(id)
    }
  })
  ipcMain.handle(LATEX_CHANNELS.completionCancel, async (event, requestId: unknown) => {
    await authorized(event)
    if (typeof requestId === 'string' && completions.get(event.sender.id)?.requestId === requestId)
      abortCompletion(event.sender.id)
  })
  // The settings window supplies only the completion selection; credentials stay in the main process.
  ipcMain.handle(LATEX_CHANNELS.completionTest, (event, selection: unknown) => {
    if (event.sender.isDestroyed() || !event.senderFrame || event.senderFrame !== event.sender.mainFrame)
      throw new Error('Unauthorized settings frame')
    return runCompletionTest(selection)
  })
  ipcMain.handle(LATEX_CHANNELS.cancelChat, async (event, requestId: unknown) => {
    await authorized(event)
    if (typeof requestId === 'string' && chats.get(event.sender.id)?.requestId === requestId)
      abortChat(event.sender.id)
  })
  ipcMain.handle(LATEX_CHANNELS.workspace, (event) =>
    withCurrentProject(event, (project) => project.workspace()),
  )
  ipcMain.handle(LATEX_CHANNELS.listFiles, (event) =>
    withCurrentProject(event, (project) => busy.has(event.sender.id) ? project.workspace() : project.listFiles()),
  )
  ipcMain.handle(LATEX_CHANNELS.readFile, (event, fileId: unknown) => {
    if (typeof fileId !== 'string') throw new Error('Invalid file identifier')
    return withCurrentProject(event, (project) => project.readFile(fileId))
  })
  ipcMain.handle(LATEX_CHANNELS.openDirectory, (event, discardChanges: unknown) =>
    withProjectOperation(event, async (_project, id, current) => {
      const initial = await stableDirtyState(event.sender, current)
      if (!initial) throw new Error('Unable to confirm current edits')
      if (initial.dirty && discardChanges !== true)
        throw new Error('Save or discard changes before opening a project')
      const unchanged = initial.unchanged
      const options: Electron.OpenDialogOptions = {
        title: labels().directory,
        properties: ['openDirectory'],
      }
      const parent = owner()
      const result = parent
        ? await dialog.showOpenDialog(parent, options)
        : await dialog.showOpenDialog(options)
      if (result.canceled || !result.filePaths[0]) return null
      if (!unchanged()) throw new Error('Project changed while choosing a folder')
      const next = await ProjectAuthority.openDirectory(result.filePaths[0])
      const latest = unchanged() && await stableDirtyState(event.sender, current)
      if (!latest || latest.dirty !== initial.dirty || !unchanged() || !latest.unchanged())
        throw new Error('Project changed while opening a folder')
      abortChat(id)
      abortCompletion(id)
      invalidateCompilation(id)
      projects.set(id, Promise.resolve(next))
      setDirtyState(event.sender, false)
      try {
        workspaceChangedHook?.(event.sender, next.workspace().name, next.directoryPath()!)
      } catch (error) {
        console.error('[latex] Workspace hook failed:', error)
      }
      return next.workspace()
    }),
  )
  ipcMain.handle(LATEX_CHANNELS.saveFile, async (event, input: unknown) => {
    const binding = projects.get(event.sender.id)
    const project = await authorized(event)
    const id = event.sender.id
    if (!binding || projects.get(id) !== binding || busy.has(id))
      throw new Error('Project operation is in progress')
    busy.add(id)
    try {
      const request = checkedSaveRequest(input)
      const wasUntitled = project.workspace().mode === 'untitled'
      const result = await project.saveFile(
        request.fileId,
        request.expectedRevision,
        request.text,
        async () => {
          const path = await chooseSavePath(preferredDirectories.get(id), 'Untitled.tex', true)
          if (projects.get(id) !== binding) throw new Error('Project changed while choosing a file')
          return path
        },
      )
      if (result.ok) {
        if (wasUntitled) invalidateCompilation(id)
        else compiler?.fileSaved(id, result.workspace.projectId, request.fileId, request.expectedRevision, result.revision, request.text)
      }
      if (result.ok && wasUntitled && projects.get(id) === binding && !event.sender.isDestroyed()) {
        const path = project.filePath(request.fileId)
        if (path) {
          try {
            fileSavedHook?.(event.sender, path)
          } catch (error) {
            console.error('[latex] Save hook failed:', error)
          }
        }
      }
      return result
    } finally {
      busy.delete(id)
    }
  })
  ipcMain.handle(LATEX_CHANNELS.saveCopy, async (event, input: unknown) => {
    const binding = projects.get(event.sender.id)
    const project = await authorized(event)
    const id = event.sender.id
    if (!binding || projects.get(id) !== binding || busy.has(id))
      throw new Error('Project operation is in progress')
    busy.add(id)
    try {
      if (!input || typeof input !== 'object') throw new Error('Invalid save request')
      const value = input as { fileId?: unknown; expectedRevision?: unknown; text?: unknown }
      if (
        typeof value.fileId !== 'string' ||
        typeof value.expectedRevision !== 'string' ||
        typeof value.text !== 'string' ||
        value.text.length > 10 * 1024 * 1024
      )
        throw new Error('Invalid save request')
      const fileName = project.fileName(value.fileId)
      const path = await chooseSavePath(preferredDirectories.get(id), fileName)
      if (!path) return 'cancelled'
      if (projects.get(id) !== binding) throw new Error('Project changed while choosing a file')
      return (await project.saveCopy(value.fileId, value.expectedRevision, value.text, path))
        ? 'saved'
        : 'conflict'
    } finally {
      busy.delete(id)
    }
  })
  ipcMain.on(LATEX_CHANNELS.dirtyChanged, (event, value: unknown) => {
    try {
      void authorized(event).catch(() => undefined)
    } catch {
      return
    }
    if (typeof value !== 'boolean') return
    dirtyVersion.set(event.sender.id, (dirtyVersion.get(event.sender.id) ?? 0) + 1)
    setDirtyState(event.sender, value)
  })
  ipcMain.on(LATEX_CHANNELS.closeSaveResult, (event, value: unknown) => {
    try {
      void authorized(event).catch(() => undefined)
    } catch {
      return
    }
    closeWaiters.get(event.sender.id)?.(value === true)
  })
  ipcMain.on(LATEX_CHANNELS.dirtyQueryResult, (event, requestId: unknown, value: unknown) => {
    try {
      void authorized(event).catch(() => undefined)
    } catch {
      return
    }
    const query = dirtyQueries.get(event.sender.id)
    if (!query || requestId !== query.requestId || typeof value !== 'boolean') return
    setDirtyState(event.sender, value)
    query.finish(value)
  })
}

const preferredDirectories = new Map<number, string>()

export function createLatexView(
  initialFilePath?: string,
  preferredDirectory?: string,
): WebContentsView {
  registerLatexIpc()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  const wc = view.webContents
  latexViews.set(wc.id, wc)
  if (preferredDirectory) preferredDirectories.set(wc.id, preferredDirectory)
  const project = initialFilePath
    ? ProjectAuthority.openFile(initialFilePath)
    : Promise.resolve(ProjectAuthority.untitled())
  void project.catch(() => undefined)
  projects.set(wc.id, project)
  wc.setWindowOpenHandler(() => ({ action: 'deny' }))
  wc.on('will-navigate', (event, url) => {
    if (!rendererLocationAllowed(url)) event.preventDefault()
  })
  wc.on('will-redirect', (event, url) => {
    if (!rendererLocationAllowed(url)) event.preventDefault()
  })
  wc.once('destroyed', () => {
    abortChat(wc.id)
    abortCompletion(wc.id)
    invalidateCompilation(wc.id)
    projects.delete(wc.id)
    latexViews.delete(wc.id)
    preferredDirectories.delete(wc.id)
    dirty.delete(wc.id)
    dirtyVersion.delete(wc.id)
    busy.delete(wc.id)
    closeWaiters.get(wc.id)?.(false)
    dirtyQueries.get(wc.id)?.finish(null)
  })
  const url = rendererUrl(runtime.rendererUrl, 'latex')
  grantInlineCompletion(wc, 'prompt', url)
  void wc
    .loadURL(url)
    .catch((error) => console.error('[latex] Failed to load renderer:', error))
  return view
}

export function requestLatexSave(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(LATEX_CHANNELS.saveRequest)
}

async function queryDirty(contents: WebContents): Promise<boolean | null> {
  if (dirtyQueries.has(contents.id)) return null
  return new Promise((resolve) => {
    const requestId = randomUUID()
    const timer = setTimeout(() => finish(null), 5000)
    const finish = (value: boolean | null) => {
      clearTimeout(timer)
      dirtyQueries.delete(contents.id)
      resolve(value)
    }
    dirtyQueries.set(contents.id, { requestId, finish })
    try {
      contents.send(LATEX_CHANNELS.dirtyQuery, requestId)
    } catch {
      finish(null)
    }
  })
}

export function shutdownLatexCompiler(): void {
  compiler?.cancelForToolchainChange()
  setup?.shutdown()
}

const pendingCloses = new Map<number, Promise<boolean>>()
export function requestLatexClose(contents: WebContents, parent?: BrowserWindow | null): Promise<boolean> {
  const id = contents.id
  const pending = pendingCloses.get(id)
  if (pending) return pending
  const request = performLatexClose(contents, parent).finally(() => pendingCloses.delete(id))
  pendingCloses.set(id, request)
  return request
}

async function performLatexClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (contents.isDestroyed()) return true
  if (busy.has(contents.id)) return false
  if ((await fenceAgentWorkspaceAuthority(contents)).state !== 'revoked') return false
  const isDirty = await queryDirty(contents)
  if (busy.has(contents.id)) return false
  if (isDirty === null) {
    const zh = getUiLang() === 'zh'
    const options: Electron.MessageBoxOptions = {
      type: 'warning', message: zh ? '编辑器未响应，无法确认修改是否已保存。' : 'The editor is not responding. Changes may be unsaved.',
      buttons: [labels().cancel, zh ? '强制关闭并放弃未保存的修改' : 'Force close and discard unsaved changes'],
      defaultId: 0, cancelId: 0, noLink: true,
    }
    const answer = parent && !parent.isDestroyed() ? await dialog.showMessageBox(parent, options) : await dialog.showMessageBox(options)
    return answer.response === 1 && !busy.has(contents.id)
  }
  if (!isDirty) return true
  if (closeWaiters.has(contents.id)) return false
  const text = labels()
  const options: Electron.MessageBoxOptions = {
    type: 'warning',
    message: text.unsaved,
    detail: text.detail,
    buttons: [text.save, text.dontSave, text.cancel],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const result =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (result.response === 2) return false
  if (result.response === 1) return true
  if (contents.isDestroyed()) return false
  const saved = await new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    closeWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      closeWaiters.delete(contents.id)
      resolve(ok)
    })
    try {
      contents.send(LATEX_CHANNELS.closeSaveRequest)
    } catch {
      closeWaiters.get(contents.id)?.(false)
    }
  })
  return saved && !contents.isDestroyed() && (await queryDirty(contents)) === false
}
