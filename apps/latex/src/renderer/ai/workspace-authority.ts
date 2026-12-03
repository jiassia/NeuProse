import { projectCheckpoint } from './project-checkpoint'
import { batchLiteral, batchRegex, locatePatches, normalized, type Patch, type PatchInput } from './source-edits'
import type { AgentVisualRenderStatus, AgentVisualCaptureRequest, AgentVisualCaptureResult } from '@neuprose/electron-utils/agent-workspace-wire'
import type { EditorState } from '@codemirror/state'
import { prepareAgentSelectionQuote } from '../../../../../packages/agent-runtime/src/ui-contracts'
import { createLiveAuthorityHandler, type LiveAuthorityReadTool, type LiveAuthorityWriteTool } from '@neuprose/electron-utils/agent-workspace-live'
import { AgentWorkspaceAuthorityError, type AgentWorkspaceRequest } from '@neuprose/electron-utils/agent-workspace-wire'
import type { LatexCompileResult, LatexCompilerStatus, LatexFileContent, LatexWorkspace } from '../../shared/ipc'

const MAX_SOURCE = 512_000
const MAX_PAGE = 128_000
const MAX_FOCUS_AGE = 300_000
const MAX_FOCUSES = 128

type Edit = { from: number; to: number; insert: string }
type Selection = { anchor: number; head: number }
interface BufferState {
  savedText?: string | null
  dirty?: boolean
  state: EditorState
  diskRevision: string
  generation: number
  writable: boolean
}
interface Dependencies {
  ensureBuffer?(id: string): Promise<void>
  openTabs?(): readonly string[]
  rootCandidates?(): readonly string[]
  dirtyIds?(): readonly string[]
  applyTo?(id: string, state: EditorState, edits: readonly Edit[], selection?: Selection): boolean
  workspace(): LatexWorkspace | null
  activeFileId(): string | null
  version(): string
  switching(): boolean
  writeBlocked(): boolean
  setRoot?(id: string): void
  canSetRoot?(): boolean
  buffer(id: string): BufferState | undefined
  rootFileId(): string
  compiler(): LatexCompilerStatus | null
  diagnostics(): { result: LatexCompileResult | null; stale: boolean; compiling: boolean }
  index(): { labels: readonly string[]; bibKeys: readonly string[]; sections?: readonly unknown[]; complete?: boolean }
  compileAndWait?(args: { waitOnly?: boolean; timeoutMs?: number }): Promise<unknown>
  visualStatus?(): Promise<Omit<AgentVisualRenderStatus, 'revision'>>
  capturePages?(input: AgentVisualCaptureRequest): Promise<Omit<AgentVisualCaptureResult, 'revision'>>
  syncForward?(id: string, line: number, column: number): Promise<unknown>
  syncInverse?(page: number, x: number, y: number): Promise<unknown>
  readFile(id: string): Promise<LatexFileContent>
  apply(state: EditorState, edits: readonly Edit[], selection?: Selection): boolean
  quoteLabel(): string
}
interface Focus {
  revision: string
  project: string
  file: string | null
  from: number
  to: number
  expires: number
  explicitSelection: boolean
  runId?: string
}
interface WriteScope {
  revision: string
  project: string
  file: string | null
  focus?: Focus
  limited: boolean
}

const fail = (code: string, message: string): never => { throw new AgentWorkspaceAuthorityError(code, message, 'none') }
const integer = (maximum: number, minimum = 0) => ({ type: 'integer', minimum, maximum })
const string = (maxLength: number) => ({ type: 'string', maxLength })
const schema = (properties: Record<string, unknown> = {}, required: string[] = []) => ({ type: 'object', additionalProperties: false, properties, required })
const definition = <E extends 'read' | 'write'>(name: string, description: string, effect: E, inputSchema = schema()) => ({ name, description, effect, inputSchema, ...(effect === 'read' ? { capturesLiveState: true } : {}) })
const sourceFile = /\.(?:tex|ltx|bib|cls|sty|bst|def|cfg|dtx|ins)$/i
const isHigh = (value: number) => value >= 0xd800 && value <= 0xdbff
const isLow = (value: number) => value >= 0xdc00 && value <= 0xdfff
const boundary = (text: string, offset: number) => !isHigh(text.charCodeAt(offset - 1)) || !isLow(text.charCodeAt(offset))

function assertText(text: string) {
  if (text.length > MAX_SOURCE) fail('PAYLOAD_LIMIT', 'LaTeX 源码超出编辑长度限制。')
  if (/[\uD800-\uDFFF]/u.test(text)) fail('INVALID_ARGUMENT', '源码含不完整的 UTF-16 字符。')
  if (/[\0\r]/.test(text)) fail('INVALID_ARGUMENT', 'LaTeX 源码必须使用 LF 换行，且不得含空字符。')
}

export function createLatexLiveAuthority(deps: Dependencies) {
  const focuses = new Map<string, Focus>()
  const runs = new Map<string, WriteScope>()
  let boundProject: string | undefined
  let epoch = 0
  let disposed = false
  const current = () => {
    const project = deps.workspace()
    const fileId = deps.activeFileId()
    const buffer = fileId ? deps.buffer(fileId) : undefined
    const file = project?.files.find((entry) => entry.id === fileId)
    return { project, file, fileId, buffer }
  }
  let fileEpoch = 0
  const revision = () => {
    const { project, fileId, buffer } = current()
    return JSON.stringify(['latex-live', project?.projectId, fileId, buffer?.generation, buffer?.diskRevision, deps.version(), deps.rootFileId(), fileEpoch])
  }
  const observed = new Map<string, string>()
  let observedRevision = ''
  const limitedScope = (request: AgentWorkspaceRequest) => {
    if (!request.guard) {
      if ([...runs.values()].some(run => run.limited)) return fail('RANGE_DENIED', '存在选区任务；读取必须携带可验证的运行身份。')
      return undefined
    }
    const run = runs.get(request.guard.runId)
    if (!run) return fail('CAPABILITY_DENIED', '请求不属于已绑定的任务。')
    if (!run.limited) return undefined
    if (!run.focus || run.file !== deps.activeFileId() || run.revision !== revision() || run.focus.expires <= Date.now()) return fail('HANDLE_STALE', '选区授权已过期。')
    return run.focus
  }
  const whole = (request: AgentWorkspaceRequest) => { if (limitedScope(request)) fail('RANGE_DENIED', '此操作需要整篇文档授权。') }
  const requireProject = () => {
    const project = deps.workspace()
    if (!project || deps.switching()) return fail('HOST_UNAVAILABLE', 'LaTeX 项目尚未就绪。')
    return project
  }
  const eligible = (project: LatexWorkspace, id?: string | null) => project.files.find(f => f.id === id && f.kind === 'text' && sourceFile.test(f.relativePath))
  const defaultFile = (project: LatexWorkspace) => {
    const active = eligible(project, deps.activeFileId()), opened = active && deps.buffer(active.id)
    if (active && opened?.writable && !opened.state.readOnly) return active
    const root = eligible(project, deps.rootFileId()), rootBuffer = root && deps.buffer(root.id)
    if (root && (!rootBuffer || rootBuffer.writable && !rootBuffer.state.readOnly)) return root
    const files = project.files.filter(f => f.kind === 'text' && /\.(?:tex|ltx)$/i.test(f.relativePath))
    const only = files.length === 1 ? files[0] : undefined, buffer = only && deps.buffer(only.id)
    return only && (!buffer || buffer.writable && !buffer.state.readOnly) ? only : undefined
  }
  const writable = () => {
    const project = requireProject()
    if (deps.writeBlocked()) return fail('CAPABILITY_DENIED', '请先结束当前编辑操作，再修改源码。')
    const { file, buffer, fileId } = current()
    if (!fileId || !file || !sourceFile.test(file.relativePath) || !buffer?.writable || buffer.state.readOnly)
      return fail('CAPABILITY_DENIED', '当前源码未打开、只读或存在磁盘冲突。')
    return { project, file, fileId, buffer }
  }
  const diagnostics = () => {
    const { result, stale, compiling } = deps.diagnostics()
    const files = new Map(deps.workspace()?.files.map((file) => [file.id, file.relativePath]))
    const items = result?.diagnostics ?? []
    return {
      status: compiling ? 'compiling' : result?.status ?? 'not-run', stale,
      buildId: result?.buildId, message: result?.message?.slice(0, 500),
      errorCount: items.filter((item) => item.severity === 'error').length,
      warningCount: items.filter((item) => item.severity === 'warning').length,
      diagnostics: items.slice(0, 100).map(({ fileId, message, ...item }) => ({
        ...item, message: message.slice(0, 500), filePath: fileId ? files.get(fileId) : undefined,
      })),
      truncated: items.length > 100,
    }
  }
  const overview = (request: AgentWorkspaceRequest) => {
    const project = requireProject()
    const { file, buffer } = current()
    const doc = buffer?.state.doc
    const focus = request.guard ? runs.get(request.guard.runId)?.focus : undefined
    const selection = focus ? { from: focus.from, to: focus.to } : undefined
    if (request.guard && runs.get(request.guard.runId)?.limited) return { activeFile: file?.relativePath, selection, revision: revision() }
    const { labels, bibKeys } = deps.index()
    const target = defaultFile(project), open = new Set(deps.openTabs?.() ?? (file ? [file.id] : []))
    const candidates = new Set(deps.rootCandidates?.() ?? [deps.rootFileId()])
    const describeFile = (entry: LatexWorkspace['files'][number]) => {
      const b = deps.buffer(entry.id)
      return { path: entry.relativePath, kind: entry.kind, active: entry.id === deps.activeFileId(), open: open.has(entry.id), root: entry.id === deps.rootFileId(), rootCandidate: candidates.has(entry.id),
        defaultWrite: entry.id === target?.id, dirty: !!b?.dirty, readOnly: entry.kind !== 'text' || !sourceFile.test(entry.relativePath) || !!b && (!b.writable || b.state.readOnly) }
    }
    const entries = (values: readonly string[]) => values.slice(0, 100).map((part) => part.slice(0, 180))
    const diagnostic = diagnostics()
    const compiler = deps.compiler()
    return {
      projectId: project.projectId, projectName: project.name.slice(0, 180), mode: project.mode,
      activeFile: file?.relativePath,
      rootFile: project.files.find((entry) => entry.id === deps.rootFileId())?.relativePath ?? null,
      defaultWriteFile: target?.relativePath ?? null, rootCandidates: project.files.filter(f => candidates.has(f.id)).map(f => f.relativePath),
      openTabs: [...open].flatMap(id => { const f = project.files.find(entry => entry.id === id); return f ? [describeFile(f)] : [] }),
      files: project.files.slice(0, 200).map(describeFile),
      filesTruncated: project.files.length > 200,
      isBlank: !!doc && !/\S/.test(doc.toString()),
      lineCount: doc?.lines ?? 0, charCount: doc?.length ?? 0,
      readOnly: !buffer?.writable || buffer.state.readOnly,
      selection: selection && doc && selection.to <= doc.length ? {
        from: selection.from, to: selection.to, selected: selection.from < selection.to,
        startLine: doc.lineAt(selection.from).number,
        endLine: doc.lineAt(Math.max(selection.from, selection.to - 1)).number,
      } : undefined,
      compiler: compiler ? { state: compiler.state, available: compiler.available } : null,
      diagnosticSummary: { status: diagnostic.status, stale: diagnostic.stale, errorCount: diagnostic.errorCount, warningCount: diagnostic.warningCount },
      labels: entries(labels), bibKeys: entries(bibKeys), revision: revision(),
    }
  }
  const validFocus = (token: unknown) => {
    const focus = typeof token === 'string' ? focuses.get(token) : undefined
    const { project, fileId } = current()
    if (!focus || focus.expires <= Date.now() || focus.project !== project?.projectId || focus.file !== fileId)
      return fail('HANDLE_STALE', '发送时的选区已过期或不属于当前文件。')
    if (focus.revision !== revision()) return fail('REVISION_CONFLICT', '源码已在发送后改变。')
    return focus
  }
  const readTools: LiveAuthorityReadTool[] = [
    { definition: definition('latex_get_context', 'Read project metadata, active source, selection coordinates and compiler status without sending the full source.', 'read'), read: (_, request) => { limitedScope(request); return overview(request) } },
    { definition: definition('latex_get_diagnostics', 'Read the last actual build status and bounded diagnostics. A stale result describes an older source revision.', 'read'), read: (_, request) => { whole(request); return diagnostics() } },
    {
      definition: definition('latex_read_source', 'Read an authorized project source file. Use either 1-based inclusive line ranges or a 0-based UTF-16 offset. Continue with nextOffset and the returned revision.', 'read', schema({
        filePath: string(4096), startLine: integer(MAX_SOURCE, 1), endLine: integer(MAX_SOURCE, 1), offset: integer(MAX_SOURCE), limit: integer(MAX_PAGE, 1), revision: string(512),
      })),
      async read(input, request) {
        const focus = limitedScope(request)
        const args = input as { filePath?: string; startLine?: number; endLine?: number; offset?: number; limit?: number; revision?: string }
        const project = requireProject()
        const file = args.filePath === undefined ? (focus ? eligible(project, focus.file) : defaultFile(project) ?? eligible(project, deps.activeFileId())) : project.files.find(entry => args.filePath === entry.relativePath)
        if (!file || file.kind !== 'text' || !sourceFile.test(file.relativePath)) return fail('CAPABILITY_DENIED', '只能读取当前项目中的 LaTeX 源文件。')
        if (args.offset !== undefined && (args.startLine !== undefined || args.endLine !== undefined))
          return fail('INVALID_ARGUMENT', '不能同时按行和偏移读取。')
        if (focus && file.id !== focus.file) return fail('RANGE_DENIED', '不可读取其他文件。')
        const before = revision()
        const opened = deps.buffer(file.id)
        const disk = opened ? undefined : await deps.readFile(file.id)
        if (deps.workspace()?.projectId !== project.projectId || deps.switching() || (!opened && deps.buffer(file.id)))
          return fail('REVISION_CONFLICT', '源码读取期间项目或缓冲区发生变化。')
        const text = opened?.state.doc.toString() ?? disk?.text
        if (typeof text !== 'string' || disk?.readOnlyReason) return fail('CAPABILITY_DENIED', '此文件没有可读取的文本源码。')
        const targetRevision = opened ? JSON.stringify([file.id, opened.diskRevision, opened.generation, deps.version()]) : JSON.stringify([file.id, disk?.revision])
        const fileRevision = revision()
        if (before !== fileRevision) return fail('REVISION_CONFLICT', '读取期间源码已改变。')
        if (observedRevision !== before) { observed.clear(); observedRevision = before }
        const previous = observed.get(file.id)
        if (previous !== undefined && previous !== targetRevision) { fileEpoch++; return fail('REVISION_CONFLICT', '目标文件的磁盘版本发生变化，请重新读取上下文。') }
        observed.set(file.id, targetRevision)
        if (args.revision !== undefined && (args.revision !== fileRevision || (previous !== undefined && previous !== targetRevision))) return fail('REVISION_CONFLICT', '源码自上一页读取后已改变。')
        const lines = text.split('\n')
        const info = JSON.stringify({ revision: fileRevision, totalLines: lines.length, totalChars: text.length })
        const start = args.startLine ?? (focus ? text.slice(0, focus.from).split('\n').length : 1)
        const last = Math.min(args.endLine ?? start + 199, start + 199, lines.length)
        if (args.offset === undefined && (start > lines.length || (args.endLine ?? start) > lines.length || last < start)) return fail('INVALID_ARGUMENT', `行范围超出文件。${info}`)
        let offset = args.offset ?? (start === 1 ? 0 : lines.slice(0, start - 1).join('\n').length + 1)
        if (offset > text.length || !boundary(text, offset)) return fail('INVALID_ARGUMENT', `偏移不在有效字符边界。${info}`)
        if (focus && args.offset !== undefined && (offset < focus.from || offset > focus.to)) return fail('RANGE_DENIED', '偏移超出选区。')
        if (focus) offset = Math.max(focus.from, offset)
        const requestedEnd = args.offset !== undefined ? text.length : last === lines.length ? text.length : lines.slice(0, last).join('\n').length + 1
        const permittedEnd = Math.min(focus?.to ?? text.length, requestedEnd)
        if (offset > permittedEnd) return fail('RANGE_DENIED', '行范围超出选区。')
        let end = Math.min(permittedEnd, offset + (args.limit ?? 32_000))
        if (!boundary(text, end)) end = end > offset + 1 ? end - 1 : end + 1
        const page = text.slice(offset, end)
        const startLine = text.slice(0, offset).split('\n').length
        const endLine = startLine + (page.endsWith('\n') ? page.slice(0, -1) : page).split('\n').length - 1
        return { filePath: file.relativePath, revision: fileRevision, text: page, unit: 'utf16', startLine, endLine,
          totalLines: lines.length, offset, totalChars: text.length, truncated: end < permittedEnd || (args.offset === undefined && last < (args.endLine ?? lines.length) && end < (focus?.to ?? text.length)),
          ...(end < (focus?.to ?? text.length) ? { nextOffset: end, ...(page.endsWith('\n') ? { nextStartLine: endLine + 1 } : {}) } : {}),
        }
      },
    },
  ]

  const addReader = (name: string, description: string, inputSchema: ReturnType<typeof schema>, read: (input: Record<string, unknown>) => unknown) => {
    readTools.push({ definition: definition(name, description, 'read', inputSchema), read: (input, request) => { whole(request); return read(input as Record<string, unknown>) } })
  }
  addReader('latex_get_outline', 'Read the project file tree, indexed sections, labels and bibliography keys; complete indicates index coverage.', schema(), () => {
    const project = requireProject(), index = deps.index()
    return { files: project.files.map(({ relativePath, kind }) => ({ path: relativePath, kind })), activeFile: current().file?.relativePath,
      rootFile: project.files.find(item => item.id === deps.rootFileId())?.relativePath, ...index, revision: revision() }
  })
  addReader('latex_search_project', 'Find literal text in authorized LaTeX project source files. Bounded by file, character and result budgets.', schema({ query: string(2048), filePath: string(4096), limit: integer(100, 1) }, ['query']), async args => {
    const project = requireProject(), before = revision(), query = args.query as string, limit = Number(args.limit ?? 50)
    if (!query) return fail('INVALID_ARGUMENT', '查询不能为空。')
    const files = project.files.filter(f => f.kind === 'text' && sourceFile.test(f.relativePath) && (!args.filePath || args.filePath === f.relativePath))
    if (args.filePath && !files.length) return fail('CAPABILITY_DENIED', '无权访问该源文件。')
    const matches: { filePath: string; line: number; from: number; to: number }[] = []
    let chars = 0, truncated = files.length > 128
    for (const file of files.slice(0, 128)) {
      if (revision() !== before || requireProject().projectId !== project.projectId) return fail('REVISION_CONFLICT', '搜索期间项目已改变。')
      const opened = deps.buffer(file.id), disk = opened ? undefined : await deps.readFile(file.id)
      if (requireProject().projectId !== project.projectId || revision() !== before) return fail('REVISION_CONFLICT', '读取期间项目已改变。')
      const text = opened?.state.doc.toString() ?? disk?.text
      if (disk?.readOnlyReason || typeof text !== 'string') { truncated = true; continue }
      chars += text.length
      if (chars > 2000000) { truncated = true; break }
      for (let at = text.indexOf(query); at >= 0; at = text.indexOf(query, at + query.length)) {
        if (matches.length >= limit) return { matches, truncated: true, revision: before }
        matches.push({ filePath: file.relativePath, line: text.slice(0, at).split('\n').length, from: at, to: at + query.length })
      }
    }
    return { matches, truncated, revision: before }
  })
  addReader('latex_read_log', 'Read a bounded window of the actual last build log.', schema({ offset: integer(10000000), limit: integer(16000, 1) }), args => {
    const { result, stale } = deps.diagnostics(), log = result?.rawLog ?? '', offset = Number(args.offset ?? 0), end = Math.min(log.length, offset + Number(args.limit ?? 4000))
    if (offset > log.length) return fail('INVALID_ARGUMENT', `日志长度为 ${log.length}。`)
    return { buildId: result?.buildId, stale, text: log.slice(offset, end), totalChars: log.length, truncated: !!result?.logTruncated || end < log.length, ...(end < log.length ? { nextOffset: end } : {}) }
  })
  if (deps.visualStatus) addReader('latex_get_render_status', 'Read actual PDF page dimensions, page count and whether the published preview is stale.', schema(), async () => ({ ...await deps.visualStatus!(), revision: revision() }))
  if (deps.syncForward) addReader('latex_synctex_forward', 'Map an authorized open source line and column to the current PDF page without changing the editor.', schema({ filePath: string(4096), line: integer(MAX_SOURCE, 1), column: integer(MAX_SOURCE, 1) }, ['line']), args => {
    const file = requireProject().files.find(f => args.filePath ? f.relativePath === args.filePath : f.id === deps.activeFileId())
    if (!file || file.kind !== 'text' || !sourceFile.test(file.relativePath)) return fail('CAPABILITY_DENIED', '无权映射此文件。')
    return deps.syncForward!(file.id, Number(args.line), Number(args.column ?? 1))
  })
  if (deps.syncInverse) addReader('latex_synctex_inverse', 'Map a current PDF coordinate to an authorized source file without navigation.', schema({ page: integer(100000, 1), x: { type: 'number', minimum: 0 }, y: { type: 'number', minimum: 0 } }, ['page', 'x', 'y']), args => deps.syncInverse!(Number(args.page), Number(args.x), Number(args.y)))

  function chooseTarget(request: AgentWorkspaceRequest, path?: string) {
    const project = requireProject(), guard = request.guard, run = guard && runs.get(guard.runId)
    if (deps.writeBlocked() || !guard || !run) return fail('CAPABILITY_DENIED', '编辑被阻止或未获得运行授权。')
    if (run.project !== project.projectId || run.file !== deps.activeFileId() || run.revision !== revision() || guard.expectedRevision !== revision()) return fail('REVISION_CONFLICT', '运行期间项目、源码或活动文件已改变。')
    if (run.focus?.explicitSelection && run.focus.expires <= Date.now()) return fail('HANDLE_STALE', '发送时的选区已过期。')
    const file = path !== undefined ? project.files.find(f => f.relativePath === path && eligible(project, f.id)) : run.limited ? eligible(project, run.focus?.file) : defaultFile(project)
    if (!file) return fail('CAPABILITY_DENIED', '请提供项目中唯一可写源码的 filePath。')
    if (run.limited && (!run.focus || file.id !== run.focus.file)) return fail('RANGE_DENIED', '请求超出发送时绑定的文件。')
    return { project, file, fileId: file.id, run }
  }
  function writeScope(request: AgentWorkspaceRequest, path?: string) {
    const target = chooseTarget(request, path), buffer = deps.buffer(target.fileId)
    if (!buffer?.writable || buffer.state.readOnly) return fail('CAPABILITY_DENIED', '目标缓冲区只读、未打开或有冲突。')
    return { ...target, buffer }
  }
  function editTool(name: string, description: string, inputSchema: ReturnType<typeof schema>, getPatches: (args: unknown, text: string, target: ReturnType<typeof writeScope>) => Patch[] | Promise<Patch[]>): LiveAuthorityWriteTool {
    return {
      definition: definition(name, description, 'write', { ...inputSchema, properties: { ...inputSchema.properties, filePath: string(4096) } }),
      async prepare(args, request) {
        const path = (args as { filePath?: string }).filePath
        const chosen = chooseTarget(request, path)
        if (!deps.buffer(chosen.fileId)) await deps.ensureBuffer?.(chosen.fileId)
        const target = writeScope(request, path)
        if (chosen.fileId !== target.fileId) return fail('REVISION_CONFLICT', '加载期间目标已改变。')
        const state = target.buffer.state
        const text = state.doc.toString()
        const patches = (await getPatches(args, text, target)).sort((a, b) => a.from - b.from || a.to - b.to)
        let length = text.length
        let delta = 0
        const edits = patches.map(({ from, to, oldText, newText }, i) => {
          if (target.run.limited && (!target.run.focus || from < target.run.focus.from || to > target.run.focus.to))
            return fail('RANGE_DENIED', '本次任务只能修改发送时选中的范围。')
          assertText(newText)
          const previous = patches[i - 1]
          if (from < 0 || to < from || to > text.length || !boundary(text, from) || !boundary(text, to) || (previous && (previous.to > from || previous.from === from)))
            return fail('INVALID_ARGUMENT', '补丁坐标越界、重叠或切断了字符。')
          if (text.slice(from, to) !== oldText) return fail('REVISION_CONFLICT', '补丁原文与当前源码不一致。')
          length += newText.length - (to - from)
          delta += newText.length - (to - from)
          return { from, to, insert: newText }
        })
        if (length > MAX_SOURCE) return fail('PAYLOAD_LIMIT', '修改后源码超过长度限制。')
        if (deps.dirtyIds && deps.applyTo) {
          const other = deps.dirtyIds().filter(id => id !== target.fileId)
          if (other.length >= 1024 || other.reduce((sum, id) => sum + (deps.buffer(id)?.state.doc.length ?? 0), length) > 4000000) return fail('PAYLOAD_LIMIT', '编辑后将超过项目检查点预算。')
        }
        // 磁盘探测无副作用；实际写入只能在共享 gate 通过后执行。
        const disk = await deps.readFile(target.fileId)
        if (disk.fileId !== target.fileId || disk.revision !== target.buffer.diskRevision || disk.readOnlyReason)
          return fail('REVISION_CONFLICT', '磁盘上的文件已改变或不可编辑。')
        const now = writeScope(request, path)
        if (now.buffer.state.doc !== state.doc || !now.buffer.state.selection.eq(state.selection))
          return fail('REVISION_CONFLICT', '准备修改时源码或选区已改变。')
        return { id: target.fileId, backgroundEdit: deps.activeFileId() !== target.fileId, changed: edits.some(part => state.sliceDoc(part.from, part.to) !== part.insert), edits, state: now.buffer.state, run: target.run, path: target.file.relativePath, delta }
      },
      commit(input) {
        const { id, backgroundEdit, changed, edits, state, run, path, delta } = input as { id: string; backgroundEdit: boolean; changed: boolean; edits: Edit[]; state: EditorState; run: WriteScope; path: string; delta: number }
        if (changed && !(deps.applyTo ? deps.applyTo(id, state, edits) : deps.apply(state, edits))) fail('REVISION_CONFLICT', '编辑器状态已改变，不能套用修改。')
        if (changed && run.focus) {
          if (run.limited) run.focus.to += delta
          else delete run.focus
        }
        run.file = deps.activeFileId(); run.revision = revision()
        return { backgroundEdit, filePath: path, mutated: changed, patches: edits.length, revision: run.revision }
      },
    }
  }
  const writeTools = [
    editTool('latex_patch_source', 'Apply edits to an authorized project source by filePath, or the default writable file, using exact text. Optional UTF-16 offsets or 1-based line bounds disambiguate matches.', schema({
      patches: { type: 'array', minItems: 1, maxItems: 50, items: schema({ from: integer(MAX_SOURCE), to: integer(MAX_SOURCE), startLine: integer(MAX_SOURCE, 1), endLine: integer(MAX_SOURCE, 1), oldText: string(MAX_SOURCE), newText: string(MAX_SOURCE) }, ['oldText', 'newText']) },
    }, ['patches']), (args, text, { run }) => locatePatches((args as { patches: PatchInput[] }).patches, text, run.limited ? run.focus! : { from: 0, to: text.length }, revision())),
    editTool('latex_batch_replace', 'Replace literal or regular expression matches within the authorized range; replacement is literal text.', schema({ search: string(2048), replacement: string(MAX_SOURCE), mode: { enum: ['literal', 'regex'] } }, ['search', 'replacement']), (input, text, { run }) => {
      const args = input as { search: string; replacement: string; mode?: string }, scope = run.limited ? run.focus! : { from: 0, to: text.length }
      return (args.mode === 'regex' ? batchRegex : batchLiteral)(text, scope, normalized(args.search), normalized(args.replacement))
    }),
    editTool('latex_replace_document', 'Replace the entire target source file only when a full rewrite is requested. Not available for selection-only tasks.', schema({ content: string(MAX_SOURCE) }, ['content']), (args, text, { run }) => {
      if (run.limited) return fail('CAPABILITY_DENIED', '本次任务只能修改所选范围。')
      return [{ from: 0, to: text.length, oldText: text, newText: (args as { content: string }).content }]
    }),
    editTool('latex_insert_at_cursor', 'Insert at the captured or target buffer caret, or replace the captured selection. If replaceSelection is false, insert after the selection.', schema({ text: string(MAX_SOURCE), replaceSelection: { type: 'boolean' } }, ['text']), (input, text, { run, fileId, buffer }) => {
      const args = input as { text: string; replaceSelection?: boolean }
      const caret = buffer.state.selection.main.head
      const range = run.focus?.file === fileId ? run.focus : { from: caret, to: caret }
      const from = args.replaceSelection === false ? range.to : range.from
      return [{ from, to: range.to, oldText: text.slice(from, range.to), newText: args.text }]
    }),
  ]

  if (deps.setRoot && deps.canSetRoot) writeTools.push({
    definition: definition('latex_set_root_file', 'Select an existing authorized TeX root file. This changes editor build settings, not disk contents.', 'write', schema({ filePath: string(4096) }, ['filePath'])),
    prepare(input, request) {
      const { run, project } = writeScope(request)
      if (run.limited) return fail('RANGE_DENIED', '选区任务不能修改主文件。')
      const path = (input as { filePath: string }).filePath, file = project.files.find(f => f.relativePath === path && f.kind === 'text' && /\.(?:tex|ltx)$/i.test(path))
      if (!file || !deps.canSetRoot!() || !deps.rootFileId()) return fail('CAPABILITY_DENIED', '只有当前项目中可恢复的 TeX 主文件可作为目标。')
      return { id: file.id, path, run }
    },
    commit(prepared) {
      const { id, path, run } = prepared as { id: string; path: string; run: WriteScope }
      const mutated = id !== deps.rootFileId()
      if (mutated) deps.setRoot!(id)
      run.revision = revision()
      return { rootFile: path, mutated, revision: run.revision }
    },
  })
  type Checkpoint = { projectId: string; fileId: string; diskRevision: string; text: string; rootId?: string } & Selection
  const validateCheckpoint = (input: unknown): Checkpoint => {
    const { project, fileId, buffer } = writable()
    const state = input as Partial<Checkpoint> | null
    if (!state || state.projectId !== project.projectId || state.fileId !== fileId || state.diskRevision !== buffer.diskRevision || typeof state.text !== 'string')
      return fail('CHECKPOINT_CONFLICT', '检查点属于其他项目、文件或磁盘版本。')
    if (deps.setRoot && (typeof state.rootId !== 'string' || (state.rootId !== deps.rootFileId() && (!deps.canSetRoot?.() || !project.files.some(f => f.id === state.rootId && f.kind === 'text' && /\.(?:tex|ltx)$/i.test(f.relativePath)))))) return fail('CHECKPOINT_CONFLICT', '主文件已失效或正在编译。')
    assertText(state.text)
    for (const offset of [state.anchor, state.head]) {
      if (typeof offset !== 'number' || !Number.isSafeInteger(offset) || offset < 0 || offset > state.text.length || !boundary(state.text, offset))
        return fail('CHECKPOINT_INVALID', '检查点选区无效。')
    }
    return state as Checkpoint
  }
  const multi = deps.dirtyIds && deps.applyTo ? projectCheckpoint({
    workspace: deps.workspace, blocked: () => deps.writeBlocked() || deps.switching(), revision, root: deps.rootFileId,
    setRoot: id => deps.setRoot?.(id), canSetRoot: () => deps.canSetRoot?.() ?? false,
    dirtyIds: deps.dirtyIds, buffer: deps.buffer, apply: deps.applyTo, read: deps.readFile,
  }) : undefined
  const handler = createLiveAuthorityHandler({
    kind: 'latex', currentRevision: revision,
    snapshot: (_, request) => {
      const project = requireProject()
      const input = request.params.input as { focusToken?: string; limitToFocus?: boolean } | undefined
      const runId = request.guard?.runId
      if (runId && !runs.has(runId) && input && (Object.hasOwn(input, 'focusToken') || Object.hasOwn(input, 'limitToFocus'))) {
        const focus = input.focusToken !== undefined ? validFocus(input.focusToken) : undefined
        if (input.limitToFocus && (!focus || focus.from === focus.to)) fail('FOCUS_REQUIRED', '本次操作必须在发送前选中源码。')
        if (focus?.runId && focus.runId !== runId) fail('HANDLE_STALE', '此选区已绑定到其他任务。')
        if (focus) focus.runId = runId
        if (runs.size >= MAX_FOCUSES) fail('PAYLOAD_LIMIT', '正在绑定的任务过多。')
        runs.set(runId, { revision: revision(), project: project.projectId, file: deps.activeFileId(), limited: input.limitToFocus === true, ...(focus ? { focus: { ...focus } } : {}) })
      }
      return overview(request)
    },
    source: async () => {
      const project = requireProject(), file = defaultFile(project) ?? eligible(project, deps.activeFileId())
      if (!file) return fail('CAPABILITY_DENIED', '当前项目没有明确的默认源码。')
      const opened = deps.buffer(file.id)
      if (opened) return opened.state.doc.toString()
      const before = revision(), disk = await deps.readFile(file.id)
      if (before !== revision() || requireProject().projectId !== project.projectId || disk.fileId !== file.id || deps.buffer(file.id)) return fail('REVISION_CONFLICT', '读取默认源码时文件或项目已改变。')
      if (typeof disk.text !== 'string' || disk.readOnlyReason) return fail('CAPABILITY_DENIED', '默认文件不是可读源码。')
      return disk.text
    },
    readTools, writeTools,
    ...(deps.compileAndWait ? { compile: async (input: { waitOnly?: boolean; timeoutMs?: number }, request: AgentWorkspaceRequest) => { whole(request); return deps.compileAndWait!(input) } } : {}),
    ...(deps.visualStatus && deps.capturePages ? { visual: {
      status: async (request: AgentWorkspaceRequest) => { whole(request); return { ...await deps.visualStatus!(), revision: revision() } },
      capturePages: async (input: AgentVisualCaptureRequest, request: AgentWorkspaceRequest) => { whole(request); return { ...await deps.capturePages!(input), revision: revision() } },
    } } : {}),
    checkpoint: multi?.adapter ?? {
      adapterVersion: deps.setRoot ? 'latex-cm-v2' : 'latex-cm-v1', components: deps.setRoot ? ['active-source', 'root-file'] : ['active-source'],
      capture() {
        const { project, fileId, buffer } = writable()
        const { anchor, head } = buffer.state.selection.main
        const text = buffer.state.doc.toString()
        assertText(text)
        const fingerprint = { projectId: project.projectId, fileId, diskRevision: buffer.diskRevision, text, ...(deps.setRoot ? { rootId: deps.rootFileId() } : {}) }
        return { state: { ...fingerprint, anchor, head }, fingerprint, complete: true }
      },
      validate: validateCheckpoint,
      restore(input) {
        const checkpoint = validateCheckpoint(input)
        const { buffer } = writable()
        if (!deps.apply(buffer.state, [{ from: 0, to: buffer.state.doc.length, insert: checkpoint.text }], { anchor: checkpoint.anchor, head: checkpoint.head }))
          fail('REVISION_CONFLICT', '编辑器状态已改变，未恢复检查点。')
        if (checkpoint.rootId && checkpoint.rootId !== deps.rootFileId()) deps.setRoot!(checkpoint.rootId)
      },
    },
  })
  return {
    captureFocus(includeSelection = false) {
      const { project, fileId, buffer } = current()
      if (disposed || !project || deps.switching()) return undefined
      for (const [token, focus] of focuses) if (focus.expires <= Date.now() || focus.project !== project.projectId) focuses.delete(token)
      if (focuses.size >= MAX_FOCUSES) focuses.delete(focuses.keys().next().value!)
      const range = buffer?.state.selection.main
      const token = crypto.randomUUID()
      focuses.set(token, { project: project.projectId, file: fileId, revision: revision(), from: (includeSelection ? range?.from : range?.head) ?? 0, to: (includeSelection ? range?.to : range?.head) ?? 0, expires: Date.now() + MAX_FOCUS_AGE, explicitSelection: includeSelection })
      return token
    },
    async handler(request: AgentWorkspaceRequest) {
      if (disposed) return fail('DOCUMENT_CLOSED', 'LaTeX 编辑器已关闭。')
      const { kind, hostEpoch } = request.binding
      if (kind !== 'latex' || !request.binding.documentId || !request.binding.workspaceId || !Number.isSafeInteger(hostEpoch) || hostEpoch < epoch)
        return fail('HOST_EPOCH_STALE', 'LaTeX 项目绑定已改变。')
      const input = request.params.input as Record<string, unknown> | undefined
      if (request.method === 'fence') {
        const result = await handler(request)
        if (request.guard) {
          runs.delete(request.guard.runId)
          for (const [token, focus] of focuses) if (focus.runId === request.guard.runId) focuses.delete(token)
        }
        return result
      }
      const project = requireProject()
      if (hostEpoch > epoch) {
        if (request.method !== 'snapshot' || request.guard || input?.referenceOnly) return fail('HOST_EPOCH_STALE', '需要新的项目快照。')
        epoch = hostEpoch
        boundProject = project.projectId
        runs.clear()
      }
      if (boundProject !== project.projectId) return fail('HOST_EPOCH_STALE', '请等待新项目完成绑定。')
      if (request.method === 'snapshot' && input?.referenceOnly === true) {
        if (request.guard || Object.keys(input).some((key) => key !== 'referenceOnly' && key !== 'focusToken'))
          return fail('INVALID_ARGUMENT', '选区引用只允许读取。')
        const focus = validFocus(input.focusToken)
        const buffer = focus.file ? deps.buffer(focus.file) : undefined
        const quote = buffer && focus.from < focus.to ? prepareAgentSelectionQuote({ label: deps.quoteLabel(), excerpt: buffer.state.sliceDoc(focus.from, focus.to) }) : undefined
        return { revision: focus.revision, value: quote ? { selectionQuote: quote } : {} }
      }
      if ((request.method === 'read' && request.params.tool === 'office_source_read') || request.method === 'restore-checkpoint') whole(request)
      if (request.method === 'restore-checkpoint' && multi) {
        if (!request.guard || request.guard.expectedRevision !== revision()) return fail('REVISION_CONFLICT', '恢复授权已过期。')
        await multi.verifyDisk(request.params.recovery?.state)
        whole(request)
      }
      return handler(request)
    },
    dispose() {
      disposed = true
      handler.dispose()
      focuses.clear()
      runs.clear()
    },
  }
}
