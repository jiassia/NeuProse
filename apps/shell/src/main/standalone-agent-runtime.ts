import {
  app,
  BrowserWindow,
  dialog,
  ipcMain,
  net,
  safeStorage,
  shell,
  webContents,
  type WebContents,
  type WebContentsView,
} from 'electron'
import { createHash, randomUUID } from 'node:crypto'
import { existsSync, mkdirSync } from 'node:fs'
import { basename, dirname, join, normalize, resolve } from 'node:path'
import { getSlideNotes } from '@neuprose/pptx-engine'
import { installRendererProtocol, atomicWriteFile } from '@neuprose/electron-utils'
import {
  agentWorkspaceBinding,
  registerAgentWorkspaceLifecycleFence,
} from '../../../../packages/electron-utils/src/agent-workspace-main'
import type { AgentDocumentKind } from '../../../../packages/agent-runtime/src/ui-contracts'
import type { ConversationScope } from '../../../../packages/agent-runtime/src/types'
import { installDocumentAgentRuntime } from './document-agent-runtime'
import { installDeepSeekAccount } from './deepseek-account'
import { readCommandModeSetting, writeCommandModeSetting } from './app-settings'
import { installAgentExtensionIpc } from './agent-extension-service'
import { createAgentWorkflowService } from './agent-workflow-service'
import { createAgentPresentationService } from './agent-presentation-service'
import { verifyBoundPresentationCompletion } from './agent-presentation-completion'
import { createAgentMcpCredentials } from './agent-mcp-credentials'
import { readAgentSourceSnapshot } from './agent-source-snapshot'
import {
  configureDocsRuntime,
  createDocsView,
  docsFilePath,
  docsIdentityEpoch,
  markDocsNewBlank,
  prepareDocsAgentSave,
  registerAiIpc,
  registerDocsIpc,
  requestDocsClose,
  setDocsFileOpenedHook,
  setDocsFileSavedHook,
  setDocsSaveAsCopyHook,
  createDocsWindow,
} from '../../../docs/src/main/docs-main'
import {
  configureSheetsRuntime,
  createSheetsView,
  prepareSheetsAgentSave,
  registerSheetsIpc,
  requestSheetsClose,
  setSheetsNewBlank,
  setSheetsWorkbookOpenedHook,
  sheetsFilePath,
} from '../../../sheets/src/main/sheets-main'
import {
  configureSlidesRuntime,
  createSlidesView,
  registerSlidesIpc,
  requestSlidesClose,
  setSlidesOpenedHook,
} from '../../../slides/src/main/slides-main'
import { sessions } from '../../../slides/src/main/session-state'
import {
  readSlidesAgentAttention,
  slidesAuthorityRevision,
  prepareSlidesAgentSave,
} from '../../../slides/src/main/agent-workspace'
import {
  configureMarkdownRuntime,
  createMarkdownView,
  markdownFilePath,
  prepareMarkdownAgentSave,
  requestMarkdownClose,
  setMarkdownFileSavedHook,
} from '../../../markdown/src/main/markdown-main'
import {
  configurePdfRuntime,
  createPdfView,
  pdfFilePath,
  preparePdfAgentSave,
  requestPdfClose,
  setPdfRedactionSavedHook,
  setPdfRenamedHook,
} from '../../../pdf/src/main/pdf-main'
import { setLatexFileSavedHook, setLatexWorkspaceChangedHook } from '../../../latex/src/main/latex-main'
import { blankPdfBuffer } from '../../../pdf/src/main/blank-pdf'

type StandaloneDocumentKind = AgentDocumentKind

const kinds: StandaloneDocumentKind[] = ['docs', 'slides', 'sheets', 'markdown', 'pdf', 'latex']
let installation: ReturnType<typeof installDocumentAgentRuntime> | undefined

function workspaceRoot(): string {
  for (const seed of [app.getAppPath(), __dirname, process.cwd()]) {
    let current = resolve(seed)
    for (;;) {
      if (
        existsSync(join(current, 'tools', 'runtime', 'manifest.json')) &&
        existsSync(join(current, 'apps'))
      )
        return current
      const parent = dirname(current)
      if (parent === current) break
      current = parent
    }
  }
  throw new Error('HOST_UNAVAILABLE: fixed standalone runtime resources are unavailable')
}

export function installStandaloneAgentRuntime(primaryKind: StandaloneDocumentKind) {
  if (installation) return installation
  const root = app.isPackaged ? undefined : workspaceRoot()
  const moduleRoot = (kind: StandaloneDocumentKind) =>
    app.isPackaged ? join(process.resourcesPath, 'modules', kind) : join(root!, 'apps', kind, 'out')
  const runtimeDirectory = app.isPackaged
    ? join(process.resourcesPath, 'agent-runtime')
    : join(root!, 'tools', 'runtime')
  const builtinSkillsDirectory = app.isPackaged
    ? join(runtimeDirectory, 'skills')
    : join(root!, 'skills')
  const userData = app.getPath('userData')
  const settingsPath = join(userData, 'app-settings.json')
  mkdirSync(userData, { recursive: true })
  const runtimePaths = (kind: StandaloneDocumentKind) => ({
    preloadPath: join(moduleRoot(kind), 'preload', 'index.js'),
    rendererFile: join(moduleRoot(kind), 'renderer', 'index.html'),
  })

  if (primaryKind !== 'docs') configureDocsRuntime(runtimePaths('docs'))
  if (primaryKind !== 'sheets')
    configureSheetsRuntime({
      ...runtimePaths('sheets'),
      ...(process.env.XLSX_SIDECAR_PATH ? { sidecarPath: process.env.XLSX_SIDECAR_PATH } : {}),
    })
  if (primaryKind !== 'slides')
    configureSlidesRuntime({
      preloadPath: runtimePaths('slides').preloadPath,
      rendererFilePath: runtimePaths('slides').rendererFile,
    })
  if (primaryKind !== 'markdown') configureMarkdownRuntime(runtimePaths('markdown'))
  if (primaryKind !== 'pdf') configurePdfRuntime(runtimePaths('pdf'))
  installRendererProtocol(
    Object.fromEntries(kinds.map((kind) => [kind, join(moduleRoot(kind), 'renderer')])),
  )
  if (primaryKind === 'markdown' || primaryKind === 'pdf' || primaryKind === 'latex') registerAiIpc()
  const initialized = new Set<StandaloneDocumentKind>([primaryKind])

  const nativeRegistration = {
    docs: registerDocsIpc,
    slides: registerSlidesIpc,
    sheets: registerSheetsIpc,
    markdown: () => {},
    pdf: () => {},
  }
  const managedKinds = new Map<number, StandaloneDocumentKind>()
  const managedWindows = new Set<BrowserWindow>()
  const latexPaths = new WeakMap<WebContents,string>()
  const pathOf = (wc: WebContents, kind: StandaloneDocumentKind) =>
    kind === 'docs'
      ? docsFilePath(wc.id)
      : kind === 'slides'
        ? sessions.get(wc.id)?.path || undefined
        : kind === 'sheets'
          ? sheetsFilePath(wc.id)
          : kind === 'markdown'
            ? markdownFilePath(wc.id)
            : kind === 'pdf' ? pdfFilePath(wc.id) : latexPaths.get(wc)
  const kindOf = (wc: WebContents): StandaloneDocumentKind | undefined => {
    if (wc.isDestroyed()) return undefined
    const managed = managedKinds.get(wc.id)
    if (managed) return managed
    try {
      const url = new URL(wc.getURL())
      if (
        url.protocol === 'neuprose-app:' &&
        kinds.includes(url.hostname as StandaloneDocumentKind) &&
        url.pathname === '/index.html'
      )
        return url.hostname as StandaloneDocumentKind
      const dev = process.env.ELECTRON_RENDERER_URL && new URL(process.env.ELECTRON_RENDERER_URL)
      if (dev && url.origin === dev.origin && ['/', '/index.html'].includes(url.pathname))
        return primaryKind
    } catch {

    }
    return undefined
  }
  const describe = (wc: WebContents) => {
    const kind = kindOf(wc)
    if (!kind) return undefined
    const filePath = pathOf(wc, kind)
    return {
      kind,
      title: filePath ? basename(filePath) : wc.getTitle() || `未命名 ${kind}`,
      ...(kind === 'docs' ? { nativeOpenEpoch: docsIdentityEpoch(wc) } : {}),
      ...(filePath ? { filePath } : {}),
    }
  }
  const lifecycleHooks = new Map<string, Set<() => void>>()
  const mcpCredentials = createAgentMcpCredentials(userData, safeStorage)
  const onExtensionsChanged = () => {
    void runtime?.retireIdleWorkers().catch(error => console.warn('回收空闲工具进程失败', error))
    for (const wc of webContents.getAllWebContents()) if (!wc.isDestroyed()) wc.send('neuprose:extensions:changed')
  }
  const extensions = installAgentExtensionIpc({
    onExtensionsChanged,
    marketplace: { fetch: (url, init) => net.fetch(url, init), openExternal: (url) => shell.openExternal(url) },
    ipcMain,
    userData,
    builtinSkillsDirectory,
    authorizeSender(event, command) {
      if (event.senderFrame !== event.sender.mainFrame || !describe(event.sender)) return false
      if (command.type !== 'mcp-register') return true
      const target =
        command.config.transport.kind === 'http'
          ? command.config.transport.url
          : `${command.config.transport.command} ${command.config.transport.args.join(' ')}`
      return (
        dialog.showMessageBoxSync({
          type: 'question',
          title: '配置外部 MCP',
          message: `允许配置 ${command.config.extensionId}？`,
          detail: `${target}\n外部服务或进程按其自身权限运行。`,
          buttons: ['允许配置', '取消'],
          defaultId: 1,
          cancelId: 1,
        }) === 0
      )
    },
    authorizeMcpCall: (request, signal) =>
      !signal.aborted && runtime?.authorizeRun(request.runId) === true,
    resolveHttpHeaders: mcpCredentials.resolveHttpHeaders,
    httpCredentials: mcpCredentials,
    recordMcpEvent: (event) => {
      if (!runtime) throw new Error('MCP_RUNTIME_UNAVAILABLE')
      runtime.recordMcpEvent(event)
    },
    chooseSkillSource: async (kind) => {
      const result = await dialog.showOpenDialog({
        title: '导入 Skill',
        properties: [kind === 'folder' ? 'openDirectory' : 'openFile'],
        ...(kind === 'folder'
          ? {}
          : {
              filters: [
                {
                  name: kind === 'zip' ? 'Skill ZIP' : 'Skill Markdown',
                  extensions: [kind === 'zip' ? 'zip' : 'md'],
                },
              ],
            }),
      })
      return result.canceled ? undefined : result.filePaths[0]
    },
  })
  const runtime: ReturnType<typeof installDocumentAgentRuntime> = installDocumentAgentRuntime({
    onExtensionsChanged,
    userData,
    runtimeDirectory,
    deepSeekAccount: installDeepSeekAccount(runtimeDirectory, userData),
    builtinSkillsDirectory,
    commandMode: () => readCommandModeSetting(settingsPath),
    setCommandMode(mode) {
      writeCommandModeSetting(settingsPath, mode)
    },
    skills: extensions.skills,
    mcp: extensions.mcp,
    describe,
    prepareNativeSave(wc, capture, signal) {
      const kind = describe(wc)?.kind
      if (kind === 'docs') return prepareDocsAgentSave(wc, capture, signal)
      if (kind === 'sheets') return prepareSheetsAgentSave(wc, capture, signal)
      if (kind === 'markdown') return prepareMarkdownAgentSave(wc, capture, signal)
      if (kind === 'pdf') return preparePdfAgentSave(wc, capture, signal)
      if (kind === 'slides') return prepareSlidesAgentSave(wc, capture, signal)
      throw new Error('CAPABILITY_UNSUPPORTED: 当前文档的原生保存适配尚不可用。')
    },
    assertNativeSavePolicy(context) {
      presentation.assertCurrentNativeSave(context)
    },
    findByPath: (path) =>
      webContents.getAllWebContents().find((wc) => {
        const current = describe(wc)?.filePath
        return current === path || (process.platform === 'win32' && !!current &&
          normalize(current).toLowerCase() === normalize(path).toLowerCase())
      }),
    pickFiles: (_wc, selection) =>
      dialog.showOpenDialog({
        title: selection === 'directory' ? '选择资料目录' : '附加任务材料',
        properties: selection === 'directory' ? ['openDirectory'] : ['openFile', 'multiSelections'],
      }),
    extraTools: async (target, run) => {
      return [
        ...(workflow?.tools(target) ?? []),
        ...(target.documentKind === 'slides' ? ((await presentation?.tools(target, run)) ?? []) : []),
      ]
    },
    resolveCompletionFailures: async (run, candidates) => {
      const document = runtime.index.getDocument(run.scope.accountScope, run.scope.documentId)
      if (document.kind !== 'slides' || document.workspaceId !== run.scope.workspaceId) return []
      return presentation?.resolveCompletionFailures(run, candidates) ?? []
    },
    verifyCompletion: async (run) => {
      const targets = await workflow?.verifyCompletion(run)
      const deck = await verifyBoundPresentationCompletion(runtime.index, run, presentation)
      return targets?.status === 'partial' ? targets : (deck ?? { status: 'completed' })
    },
    fenceRun: async (run) => {
      const targets = await workflow?.fenceRun(run)
      const deck = await presentation?.fenceRun(run)
      return {
        state: targets?.state === 'unknown' || deck?.state === 'unknown' ? 'unknown' : 'revoked',
      }
    },
    settleRun: async (run) => {
      await presentation?.settleRun(run)
      for (const remove of lifecycleHooks.get(run.runId) ?? []) remove()
      lifecycleHooks.delete(run.runId)
    },
    allowSourceDetach: (run) => workflow?.sourceReadOnlyContinuationAllowed(run) === true,
    readOnlySourceRun: (run) => (workflow?.inspectSourceRun(run)?.targets.length ?? 0) > 0,
    readContextResource: (scope, id) => workflow?.readContextResource(scope, id),
  })
  const readSource = async (scope: ConversationScope) => {
    const source = await readAgentSourceSnapshot(scope, (requested) => ({
      webContents: runtime.service.webContentsFor(requested),
      title: runtime.index.getDocument(requested.accountScope, requested.documentId).title,
    }))
    const documentKind = source.binding.kind
    if (documentKind === 'latex')
      throw new Error('CAPABILITY_UNSUPPORTED: LaTeX is not a standalone presentation source')
    const attached = await runtime.contextResources.readAttachedSources(scope)
    if (!attached.references.length) return source
    if (
      attached.references.some(
        (reference) => reference.kind !== 'image' && reference.parseStatus !== 'ready',
      )
    )
      throw new Error(
        'MODEL_CAPABILITY_MISSING: attached material requires complete text extraction',
      )
    const text = [source.text, attached.text].filter(Boolean).join('\n\n')
    const revision = createHash('sha256')
      .update(source.revision)
      .update(
        JSON.stringify(
          attached.references.map((reference) => [reference.referenceId, reference.sha256]),
        ),
      )
      .update(text)
      .digest('hex')
    const assets = [...(source.assets ?? []), ...(attached.assets ?? [])].map((asset) => ({
      ...asset,
      semanticSource: {
        ...asset.semanticSource,
        documentId: source.binding.documentId,
        documentKind,
        revision,
      },
    }))
    return {
      ...source,
      revision,
      targetRevision: source.targetRevision ?? source.revision,
      text,
      assets,
      assetCoverage: {
        complete: source.assetCoverage?.complete ?? source.assets?.length === 0,
        discovered:
          (source.assetCoverage?.discovered ?? source.assets?.length ?? 0) +
          (attached.assets?.length ?? 0),
        captured: assets.length,
        totalOriginalBytes: assets.reduce((sum, asset) => sum + asset.byteLength, 0),
        omissions: source.assetCoverage?.omissions ?? [],
      },
    }
  }
  async function waitSlides(wc: WebContents) {
    const deadline = Date.now() + 30_000
    while (!sessions.has(wc.id)) {
      if (wc.isDestroyed() || Date.now() > deadline)
        throw new Error('HOST_UNAVAILABLE: presentation target did not initialize')
      await new Promise((resolve) => setTimeout(resolve, 25))
    }
    return sessions.get(wc.id)!
  }
  async function createTargetWindow(kind: Exclude<StandaloneDocumentKind, 'latex'>, title: string) {
    if (!initialized.has(kind)) {
      nativeRegistration[kind]()
      initialized.add(kind)
    }
    let view: WebContentsView
    if (kind === 'docs') {
      view = createDocsView()
      markDocsNewBlank(view.webContents.id)
    } else if (kind === 'slides') view = createSlidesView()
    else if (kind === 'sheets') {
      setSheetsNewBlank()
      view = createSheetsView({ includeAiHandlers: false })
    } else if (kind === 'markdown') view = createMarkdownView()
    else {
      const folder = join(userData, 'agent-generated-targets')
      mkdirSync(folder, { recursive: true })
      const file = join(folder, `${randomUUID()}.pdf`)
      await atomicWriteFile(file, await blankPdfBuffer())
      view = createPdfView(file)
    }
    const wc = view.webContents
    managedKinds.set(wc.id, kind)
    const win = new BrowserWindow({ width: 1280, height: 900, title })
    managedWindows.add(win)
    win.contentView.addChildView(view)
    const resize = () => {
      const [width, height] = win.getContentSize()
      view.setBounds({ x: 0, y: 0, width, height })
    }
    resize()
    win.on('resize', resize)
    const close = {
      docs: requestDocsClose,
      slides: requestSlidesClose,
      sheets: requestSheetsClose,
      markdown: requestMarkdownClose,
      pdf: requestPdfClose,
    }[kind]
    let closing = false
    win.on('close', (event) => {
      if (closing || wc.isDestroyed()) return
      event.preventDefault()
      closing = true
      void close(wc, win).then(
        (proceed) => {
          if (proceed && !win.isDestroyed()) {
            wc.close()
            win.destroy()
          } else closing = false
        },
        () => {
          closing = false
        },
      )
    })
    win.on('closed', () => {
      managedWindows.delete(win)
      managedKinds.delete(wc.id)
      if (!wc.isDestroyed()) wc.close()
    })
    return wc
  }
  const workflow: ReturnType<typeof createAgentWorkflowService> = createAgentWorkflowService({
    ledger: runtime.ledger,
    index: runtime.index,
    resourceDirectory: join(userData, 'agent-workflow-resources'),
    router: () => runtime.router,
    readSource,
    authorizeRun: (id) => runtime.authorizeRun(id),
    createTarget: async (input) => {
      if (input.kind === 'latex')
        throw new Error('CAPABILITY_UNSUPPORTED: LaTeX is not a standalone workflow target')
      const wc = await createTargetWindow(input.kind, input.title)
      await runtime.service.bindWorkflowTarget(wc, input.targetScope)
      if (input.kind === 'slides') await waitSlides(wc)
      return { scope: input.targetScope, binding: agentWorkspaceBinding(wc) }
    },
    receiptIds: (run) =>
      runtime.router
        .replay(run.scope, undefined, 500)
        .events.filter((event) => event.runId === run.runId && event.kind === 'tool')
        .flatMap((event) => {
          const result = (
            event.payload as {
              result?: {
                receiptId?: unknown
                saveId?: unknown
                state?: string
                operationId?: unknown
                checkpointReceipt?: { checkpointId?: unknown }
                receipt?: { commitId?: unknown }
              }
            }
          ).result
          return [
            result?.receiptId,
            result?.saveId,
            result?.receipt?.commitId,
            result?.checkpointReceipt?.checkpointId,
            ...(result?.state === 'saved' ? [result.operationId] : []),
          ].filter((value): value is string => typeof value === 'string')
        }),
  })
  const presentation: ReturnType<typeof createAgentPresentationService> =
    createAgentPresentationService({
      ledger: runtime.ledger,
      requireCreationReview: true,

      maxRepairRounds: 3,
      ...(process.platform === 'win32' ? { image2pptRuntimeModulePath: app.isPackaged
        ? join(process.resourcesPath, 'image2ppt-runtime', 'index.cjs')
        : join(root!, 'tools', 'image2ppt-runtime', 'index.cjs') } : {}),
      userData,
      defaultSaveDirectory: () => app.getPath('documents'),
      authorizeRun: (id) => runtime.authorizeRun(id),
      authorizeVerification: (id) => runtime.authorizeVerification(id),
      saveCurrentNative: context => runtime.saveCurrentNative(context),
      resolveCurrentTarget(scope) {
        const wc = runtime.service.webContentsFor(scope)
        const binding = agentWorkspaceBinding(wc)
        const session = sessions.get(wc.id)
        if (
          !session ||
          !binding ||
          binding.kind !== 'slides' ||
          binding.documentId !== scope.documentId ||
          binding.workspaceId !== scope.workspaceId
        ) return undefined
        return {
          workspaceId: scope.workspaceId,
          documentId: scope.documentId,
          conversationId: scope.conversationId,
          session,
        }
      },
      readCurrentPublication(scope) {
        const wc = runtime.service.webContentsFor(scope),
          session = sessions.get(wc.id),
          binding = agentWorkspaceBinding(wc)
        if (!session || !binding || binding.kind !== 'slides' || binding.documentId !== scope.documentId || binding.workspaceId !== scope.workspaceId)
          throw new Error('DOCUMENT_CLOSED: current native presentation provenance is unavailable')
        return session.presentationPublication
      },
      readAttention(scope, runId) {
        const session = sessions.get(runtime.service.webContentsFor(scope).id)
        return session ? readSlidesAgentAttention(session, runId) : undefined
      },
      resolveSource: async (scope) => {
        const reference = workflow!.readReference(scope)
        if (!reference) return readSource(scope)
        const wc = runtime.service.webContentsFor(scope),
          targetBinding = agentWorkspaceBinding(wc)
        const authorized = runtime.index
          .listReferences(scope)
          .find(
            (item) => item.status === 'active' && item.referenceId === reference.sourceReferenceId,
          )
        if (!targetBinding || !authorized)
          throw new Error('REFERENCE_REVOKED: source reference is unavailable')
        return {
          ...reference,
          authorizedTargetScope: scope,
          sourceReferenceId: authorized.referenceId,
          targetBinding,
          targetRevision: slidesAuthorityRevision(await waitSlides(wc)),
        }
      },
      createTarget: async (input) => {
        const wc = runtime.service.webContentsFor(input.sourceScope),
          session = await waitSlides(wc)
        const record = runtime.ledger.getControl<{
          source: { targetRevision?: string; revision: string }
        }>('presentation-sources', input.runId)
        const expected = record?.source.targetRevision ?? record?.source.revision
        if (expected && expected !== slidesAuthorityRevision(session))
          throw new Error('REVISION_CONFLICT: target changed after source capture')
        const prompt = runtime.ledger.getInput(input.sourceScope, input.runId).prompt
        const occupied = session.opened.deck.slides.some(
          (slide) =>
            slide.elements.length > 0 ||
            getSlideNotes(session.opened.archive, slide.path).trim().length > 0,
        )
        if (
          occupied &&
          !workflow!.readReference(input.sourceScope) &&
          !/(?:替换|覆盖|重做|重建)\s*(?:当前|本|这份|这个)|(?:replace|overwrite|regenerate)\s+(?:the\s+)?current/iu.test(
            prompt,
          )
        )
          throw new Error(
            'TARGET_REQUIRED: create an independent workflow target for the new presentation',
          )
        const hooks = lifecycleHooks.get(input.runId) ?? new Set<() => void>()
        if (!hooks.size)
          hooks.add(
            registerAgentWorkspaceLifecycleFence(wc, `presentation:${input.runId}`, async () => {
              const run = await runtime.router.cancel({
                scope: input.sourceScope,
                runId: input.runId,
              })
              return {
                state: ['cancelled', 'completed', 'partial', 'failed', 'interrupted'].includes(
                  run.status,
                )
                  ? 'revoked'
                  : 'unknown',
              }
            }),
          )
        lifecycleHooks.set(input.runId, hooks)
        return {
          workspaceId: input.sourceScope.workspaceId,
          session,
          documentId: input.sourceScope.documentId,
          conversationId: input.sourceScope.conversationId,
        }
      },
      targetIsOpen: (target) => [...sessions.values()].includes(target.session),
    })
  const saved = (wc: WebContents, path: string) => {
    void runtime.service
      .notifySaved(wc, path)
      .catch(() => console.warn('[agent] standalone file identity requires reconciliation'))
  }
  setDocsSaveAsCopyHook({
    shouldSaveAsCopy: (wc) => runtime.service.hasActiveEditorRun(wc),
    async openCopy(source, path) {
      const target = createDocsWindow(path).webContents
      await runtime.service.linkSavedCopy(source, target, path)
    },
  })
  setDocsFileSavedHook((wc, path) => {
    void runtime.service
      .notifySaved(wc, path, { preserveConversation: true })
      .catch(() => console.warn('[agent] standalone Word identity requires reconciliation'))
  })
  setDocsFileOpenedHook((id, path) => {
    const wc = webContents.fromId(id)
    if (wc) void runtime.service.notifyOpened(wc, path)
      .catch(() => console.warn('[agent] standalone Word open identity requires reconciliation'))
  })
  if (primaryKind === 'latex') {
    setLatexFileSavedHook((wc,path) => { latexPaths.set(wc,path); void runtime.service.notifySaved(wc,path,{preserveConversation:true}).catch(() => console.warn('LaTeX 保存后身份待核对')) })
    setLatexWorkspaceChangedHook((wc) => { latexPaths.delete(wc); void runtime.service.notifyWorkspaceChanged(wc).catch(() => console.warn('LaTeX 工作区身份待核对')) })
  }
  setSlidesOpenedHook(saved)
  setSheetsWorkbookOpenedHook(saved)
  setMarkdownFileSavedHook(saved)
  setPdfRedactionSavedHook(saved)
  setPdfRenamedHook((_wc, oldPath, newPath) => {
    void runtime.service
      .notifyRenamed(oldPath, newPath)
      .catch(() => console.warn('[agent] standalone rename requires reconciliation'))
  })
  let quitting = false,
    shutdownFinished = false

  app.on('will-quit', (event) => {
    if (shutdownFinished) return
    event.preventDefault()
    if (quitting) return
    quitting = true
    void (async () => {
      await runtime.close()
      await presentation?.close()
      workflow?.close()
      await extensions.dispose()
    })()
      .catch((error) => console.warn('[agent] standalone shutdown requires reconciliation:', error))
      .finally(() => {
        shutdownFinished = true
        setImmediate(() => app.quit())
      })
  })
  installation = runtime
  return runtime
}
